VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{38911DA0-E448-11D0-84A3-00DD01104159}#1.1#0"; "ComCt332.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWellEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Well"
   ClientHeight    =   8265
   ClientLeft      =   5400
   ClientTop       =   2790
   ClientWidth     =   11280
   ControlBox      =   0   'False
   HelpContextID   =   12
   Icon            =   "Welledit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8265
   ScaleWidth      =   11280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5400
      Top             =   3585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TabDlg.SSTab tabwell 
      Height          =   7680
      Left            =   150
      TabIndex        =   103
      TabStop         =   0   'False
      Top             =   450
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   13547
      _Version        =   393216
      Style           =   1
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   706
      TabCaption(0)   =   "Well"
      TabPicture(0)   =   "Welledit.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "frmDates"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame12"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Location"
      TabPicture(1)   =   "Welledit.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).Control(1)=   "Frame3"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Objectives"
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5"
      Tab(2).Control(1)=   "Frame6"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "Geology  Summary"
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "rtfGeoSummary"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Drilling Summary"
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "rtfDrilling"
      Tab(4).ControlCount=   1
      Begin VB.Frame Frame3 
         Caption         =   "Geographic Location"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3645
         Left            =   -74880
         TabIndex        =   114
         Top             =   690
         Width           =   8775
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Longitude"
            Height          =   315
            HelpContextID   =   630
            Index           =   14
            Left            =   1950
            MaxLength       =   25
            TabIndex        =   20
            Tag             =   "Well's Longitude Location"
            Top             =   780
            Width           =   405
         End
         Begin VB.Frame fraBottomLocation 
            Caption         =   "Bottom Hole Location"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1185
            Left            =   240
            TabIndex        =   28
            Top             =   2310
            Width           =   8295
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Northing"
               Height          =   315
               HelpContextID   =   610
               Index           =   5
               Left            =   5220
               TabIndex        =   161
               Tag             =   "Wells Northing Location"
               Text            =   "12345678901.123"
               Top             =   780
               Width           =   1425
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Easting"
               Height          =   315
               HelpContextID   =   620
               Index           =   4
               Left            =   5220
               TabIndex        =   160
               Tag             =   "Well's Easting Location "
               Text            =   "1234567890.123"
               Top             =   420
               Width           =   1425
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Longitude"
               Height          =   315
               HelpContextID   =   630
               Index           =   25
               Left            =   2190
               MaxLength       =   25
               TabIndex        =   40
               Tag             =   "Well's Longitude Location"
               Top             =   780
               Width           =   825
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Latitude"
               Height          =   315
               HelpContextID   =   640
               Index           =   21
               Left            =   1710
               MaxLength       =   25
               TabIndex        =   34
               Tag             =   "Well's Latitude Location"
               Top             =   420
               Width           =   405
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Longitude"
               Height          =   315
               HelpContextID   =   630
               Index           =   24
               Left            =   1710
               MaxLength       =   25
               TabIndex        =   39
               Tag             =   "Well's Longitude Location"
               Top             =   780
               Width           =   405
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Longitude"
               Height          =   315
               HelpContextID   =   630
               Index           =   23
               Left            =   1110
               MaxLength       =   25
               TabIndex        =   38
               Tag             =   "Well's Longitude Location"
               Top             =   780
               Width           =   525
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Latitude"
               Height          =   315
               HelpContextID   =   640
               Index           =   20
               Left            =   1110
               MaxLength       =   25
               TabIndex        =   33
               Tag             =   "Well's Latitude Location"
               Top             =   420
               Width           =   525
            End
            Begin VB.TextBox txtGeo 
               Alignment       =   1  'Right Justify
               DataField       =   "Latitude"
               Height          =   315
               HelpContextID   =   640
               Index           =   22
               Left            =   2190
               MaxLength       =   25
               TabIndex        =   35
               Tag             =   "Well's Latitude Location"
               Top             =   420
               Width           =   825
            End
            Begin VB.ComboBox cboMeriBottom 
               Height          =   315
               Left            =   3120
               TabIndex        =   41
               Top             =   780
               Width           =   555
            End
            Begin VB.ComboBox cboHemiBottom 
               Height          =   315
               Left            =   3120
               TabIndex        =   36
               Text            =   " "
               Top             =   420
               Width           =   555
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               Caption         =   "Easting (m)"
               Height          =   255
               Left            =   4200
               TabIndex        =   163
               Top             =   480
               Width           =   915
            End
            Begin VB.Label Label43 
               Alignment       =   1  'Right Justify
               Caption         =   "Northing (m)"
               Height          =   255
               Left            =   4170
               TabIndex        =   162
               Top             =   840
               Width           =   945
            End
            Begin VB.Label Label39 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "Deg"
               Height          =   195
               Left            =   1095
               TabIndex        =   29
               Top             =   180
               Width           =   375
            End
            Begin VB.Label Label41 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Longitude"
               Height          =   345
               Left            =   150
               TabIndex        =   37
               Top             =   840
               Width           =   795
            End
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Latitude"
               Height          =   345
               Left            =   330
               TabIndex        =   32
               Top             =   480
               Width           =   615
            End
            Begin VB.Label Label31 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "Seconds"
               Height          =   195
               Left            =   2250
               TabIndex        =   31
               Top             =   180
               Width           =   645
            End
            Begin VB.Label Label32 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "Min"
               Height          =   195
               Left            =   1665
               TabIndex        =   30
               Top             =   180
               Width           =   375
            End
         End
         Begin VB.PictureBox Frame3Pic 
            BorderStyle     =   0  'None
            Height          =   345
            Left            =   1350
            ScaleHeight     =   345
            ScaleWidth      =   5775
            TabIndex        =   157
            TabStop         =   0   'False
            Top             =   1230
            Width           =   5775
            Begin VB.CommandButton cmdGeo2Utm 
               Caption         =   "Convert LL to EN"
               Height          =   345
               Left            =   0
               TabIndex        =   159
               Top             =   0
               Width           =   1485
            End
            Begin VB.CommandButton cmdUtm2Geo 
               Caption         =   "Convert EN to LL"
               Height          =   345
               Left            =   4080
               TabIndex        =   158
               Top             =   0
               Width           =   1485
            End
         End
         Begin TrueDBGrid80.TDBGrid tdbgEllipsoid 
            Height          =   525
            Left            =   1350
            TabIndex        =   27
            Top             =   1710
            Width           =   6255
            _ExtentX        =   11033
            _ExtentY        =   926
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Geodetic Ellipsoid"
            Columns(0).DataField=   ""
            Columns(0).DropDown=   "tddEllipsoid"
            Columns(0).DropDown.vt=   8
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Geodetic Datum"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "MajorSemi_Axis"
            Columns(2).DataField=   "MajorSemi_Axis"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Ellipsoid_Id"
            Columns(4).DataField=   "Ellipsoid_Id"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Datum_Id"
            Columns(5).DataField=   "Datum_Id"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   6
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).RecordSelectors=   0   'False
            Splits(0).RecordSelectorWidth=   503
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=6"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=5768"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5689"
            Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=516"
            Splits(0)._ColumnProps(5)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(7)=   "Column(0).AutoDropDown=1"
            Splits(0)._ColumnProps(8)=   "Column(1).Width=2858"
            Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2778"
            Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8708"
            Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(13)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(16)=   "Column(2).Visible=0"
            Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(18)=   "Column(2).DropDownList=1"
            Splits(0)._ColumnProps(19)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(22)=   "Column(3).Visible=0"
            Splits(0)._ColumnProps(23)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(24)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(27)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(28)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(29)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(30)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(31)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(32)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(33)=   "Column(5).Order=6"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   13160660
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
            _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
            _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
            _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
            _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
            _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
            _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
            _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
            _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
            _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
            _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
            _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
            _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
            _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
            _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
            _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=3,.locked=0"
            _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2"
            _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
            _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
            _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11,.alignment=3,.locked=-1"
            _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12,.alignment=2"
            _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13,.alignment=3"
            _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
            _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
            _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
            _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
            _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
            _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
            _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
            _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
            _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=48,.parent=11"
            _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=45,.parent=12"
            _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=46,.parent=13"
            _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=47,.parent=15"
            _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=52,.parent=11"
            _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=49,.parent=12"
            _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=50,.parent=13"
            _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=51,.parent=15"
            _StyleDefs(54)  =   "Named:id=29:Normal"
            _StyleDefs(55)  =   ":id=29,.parent=0"
            _StyleDefs(56)  =   "Named:id=30:Heading"
            _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(58)  =   ":id=30,.wraptext=-1"
            _StyleDefs(59)  =   "Named:id=31:Footing"
            _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(61)  =   "Named:id=32:Selected"
            _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(63)  =   "Named:id=33:Caption"
            _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(65)  =   "Named:id=34:HighlightRow"
            _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(67)  =   "Named:id=35:EvenRow"
            _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(69)  =   "Named:id=36:OddRow"
            _StyleDefs(70)  =   ":id=36,.parent=29"
            _StyleDefs(71)  =   "Named:id=55:RecordSelector"
            _StyleDefs(72)  =   ":id=55,.parent=30"
            _StyleDefs(73)  =   "Named:id=58:FilterBar"
            _StyleDefs(74)  =   ":id=58,.parent=29"
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Rig Name"
            Height          =   315
            HelpContextID   =   600
            Index           =   12
            Left            =   7980
            MaxLength       =   50
            TabIndex        =   25
            Tag             =   "Name of Rig"
            Top             =   420
            Width           =   555
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Easting"
            Height          =   315
            HelpContextID   =   620
            Index           =   2
            Left            =   5460
            TabIndex        =   23
            Tag             =   "Well's Easting Location "
            Text            =   "1234567890.123"
            Top             =   420
            Width           =   1425
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Northing"
            Height          =   315
            HelpContextID   =   610
            Index           =   3
            Left            =   5460
            TabIndex        =   24
            Tag             =   "Wells Northing Location"
            Text            =   "12345678901.123"
            Top             =   780
            Width           =   1425
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Longitude"
            Height          =   315
            HelpContextID   =   630
            Index           =   16
            Left            =   2430
            MaxLength       =   25
            TabIndex        =   21
            Tag             =   "Well's Longitude Location"
            Top             =   780
            Width           =   825
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Latitude"
            Height          =   315
            HelpContextID   =   640
            Index           =   15
            Left            =   1950
            MaxLength       =   25
            TabIndex        =   16
            Tag             =   "Well's Latitude Location"
            Top             =   420
            Width           =   405
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Longitude"
            Height          =   315
            HelpContextID   =   630
            Index           =   1
            Left            =   1350
            MaxLength       =   25
            TabIndex        =   19
            Tag             =   "Well's Longitude Location"
            Top             =   780
            Width           =   525
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Latitude"
            Height          =   315
            HelpContextID   =   640
            Index           =   0
            Left            =   1350
            MaxLength       =   25
            TabIndex        =   15
            Tag             =   "Well's Latitude Location"
            Top             =   420
            Width           =   525
         End
         Begin VB.TextBox txtGeo 
            Alignment       =   1  'Right Justify
            DataField       =   "Latitude"
            Height          =   315
            HelpContextID   =   640
            Index           =   17
            Left            =   2430
            MaxLength       =   25
            TabIndex        =   17
            Tag             =   "Well's Latitude Location"
            Top             =   420
            Width           =   825
         End
         Begin VB.ComboBox cboNHemi 
            Height          =   315
            Left            =   7995
            TabIndex        =   26
            Top             =   780
            Width           =   555
         End
         Begin VB.ComboBox cboMeri 
            Height          =   315
            Left            =   3360
            TabIndex        =   22
            Top             =   780
            Width           =   555
         End
         Begin VB.ComboBox cboHemi 
            Height          =   315
            Left            =   3360
            TabIndex        =   18
            Text            =   " "
            Top             =   420
            Width           =   555
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "Hemisphere"
            Height          =   255
            Left            =   6990
            TabIndex        =   140
            Top             =   840
            Width           =   885
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            Caption         =   "UTM Zone"
            Height          =   255
            Left            =   6960
            TabIndex        =   134
            Top             =   480
            Width           =   915
         End
         Begin VB.Label Label38 
            Alignment       =   2  'Center
            Caption         =   "Seconds"
            Height          =   195
            Left            =   2490
            TabIndex        =   133
            Top             =   180
            Width           =   645
         End
         Begin VB.Label Label37 
            Alignment       =   2  'Center
            Caption         =   "Min"
            Height          =   195
            Left            =   1905
            TabIndex        =   132
            Top             =   180
            Width           =   375
         End
         Begin VB.Label Label36 
            Alignment       =   2  'Center
            Caption         =   "Deg"
            Height          =   195
            Left            =   1335
            TabIndex        =   131
            Top             =   180
            Width           =   375
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            Caption         =   "Northing (x)"
            Height          =   255
            Left            =   3990
            TabIndex        =   119
            Top             =   840
            Width           =   1365
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Easting (x)"
            Height          =   255
            Left            =   4005
            TabIndex        =   118
            Top             =   480
            Width           =   1350
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "Longitude"
            Height          =   345
            Left            =   390
            TabIndex        =   117
            Top             =   840
            Width           =   795
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Latitude"
            Height          =   345
            Left            =   570
            TabIndex        =   116
            Top             =   480
            Width           =   615
         End
      End
      Begin RichTextLib.RichTextBox rtfDrilling 
         DataField       =   "Drilling Summary"
         Height          =   4035
         Left            =   -74910
         TabIndex        =   65
         Top             =   480
         Width           =   7245
         _ExtentX        =   12779
         _ExtentY        =   7117
         _Version        =   393217
         BorderStyle     =   0
         HideSelection   =   0   'False
         ScrollBars      =   3
         RightMargin     =   0.5
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"Welledit.frx":0044
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin RichTextLib.RichTextBox rtfGeoSummary 
         DataField       =   "Geological Summary"
         Height          =   4605
         Left            =   -74910
         TabIndex        =   64
         Top             =   480
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   8123
         _Version        =   393217
         BorderStyle     =   0
         HideSelection   =   0   'False
         ScrollBars      =   3
         RightMargin     =   0.5
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"Welledit.frx":00BB
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame Frame12 
         Caption         =   "Costing / Time"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2955
         Left            =   4980
         TabIndex        =   102
         Top             =   4560
         Width           =   3915
         Begin VB.TextBox txtAFE_Amount 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Cost Code"
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   96
            Top             =   1770
            Width           =   1755
         End
         Begin VB.TextBox txtDaysFromSpud 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   93
            TabStop         =   0   'False
            Top             =   1050
            Width           =   1755
         End
         Begin VB.TextBox txtDaysOnContract 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   330
            Width           =   1755
         End
         Begin VB.TextBox txtTotalDaysOnLocation 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   91
            TabStop         =   0   'False
            Top             =   675
            Width           =   1755
         End
         Begin VB.TextBox txtAvgDailyCost 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   98
            TabStop         =   0   'False
            Top             =   2130
            Width           =   1755
         End
         Begin VB.TextBox txtTotalWellCost 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   100
            TabStop         =   0   'False
            Top             =   2490
            Width           =   1755
         End
         Begin VB.TextBox txtCostCode 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Cost Code"
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   95
            Top             =   1410
            Width           =   1755
         End
         Begin MSMask.MaskEdBox mskAFE_Amount 
            Height          =   315
            Left            =   1500
            TabIndex        =   97
            Tag             =   "Enter the wells daily cost. (Numeric field)."
            Top             =   1770
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   12640511
            AllowPrompt     =   -1  'True
            AutoTab         =   -1  'True
            Enabled         =   0   'False
            Format          =   "$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label lblCostPct 
            Caption         =   "100.0%"
            Height          =   195
            Left            =   3270
            TabIndex        =   101
            Top             =   2550
            Width           =   525
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            Caption         =   "AFE Amount"
            Height          =   195
            Left            =   300
            TabIndex        =   87
            Top             =   1860
            Width           =   1095
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            Caption         =   "Days from Spud"
            Height          =   195
            Left            =   60
            TabIndex        =   92
            Top             =   1110
            Width           =   1335
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            Caption         =   "Days On Contract"
            Height          =   195
            Left            =   60
            TabIndex        =   88
            Top             =   390
            Width           =   1335
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            Caption         =   "Days On Location"
            Height          =   195
            Left            =   60
            TabIndex        =   90
            Top             =   750
            Width           =   1335
         End
         Begin VB.Label Label58 
            Alignment       =   1  'Right Justify
            Caption         =   "Avg Daily Cost"
            Height          =   195
            Left            =   300
            TabIndex        =   86
            Top             =   2220
            Width           =   1095
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            Caption         =   "Total Well Cost"
            Height          =   195
            Left            =   300
            TabIndex        =   99
            Top             =   2550
            Width           =   1095
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            Caption         =   "AFE Code"
            Height          =   195
            Left            =   300
            TabIndex        =   94
            Top             =   1500
            Width           =   1095
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Depths"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3270
         Left            =   -74880
         TabIndex        =   123
         Top             =   3480
         Width           =   8775
         Begin VB.TextBox txtObj 
            DataField       =   "Logger TD"
            Height          =   315
            HelpContextID   =   460
            Index           =   9
            Left            =   2160
            MaxLength       =   10
            TabIndex        =   173
            Tag             =   "Logger TD (md)"
            Top             =   2100
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Logger TVDSS"
            Height          =   315
            HelpContextID   =   450
            Index           =   10
            Left            =   2160
            MaxLength       =   12
            TabIndex        =   172
            Tag             =   "Logger TD (tvdss)"
            Top             =   2460
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Planned TD"
            Height          =   315
            HelpContextID   =   490
            Index           =   4
            Left            =   2160
            MaxLength       =   10
            TabIndex        =   58
            Tag             =   "Planned TD (MD)"
            Top             =   300
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Planned TVDSS"
            Height          =   315
            HelpContextID   =   480
            Index           =   5
            Left            =   2160
            MaxLength       =   12
            TabIndex        =   59
            Tag             =   "Planned TD (tvdss)"
            Top             =   660
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Plugback TD (MD)"
            Height          =   315
            HelpContextID   =   470
            Index           =   6
            Left            =   2160
            MaxLength       =   10
            TabIndex        =   60
            Tag             =   "Plugback (MD)"
            Top             =   1020
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Post Drill TVDSS"
            Height          =   315
            HelpContextID   =   450
            Index           =   8
            Left            =   2160
            MaxLength       =   12
            TabIndex        =   62
            Tag             =   "Driller's TD (tvdss)"
            Top             =   1740
            Width           =   1215
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Post Drill TD"
            Height          =   315
            HelpContextID   =   460
            Index           =   7
            Left            =   2160
            MaxLength       =   10
            TabIndex        =   61
            Tag             =   "Driller's TD (md)"
            Top             =   1380
            Width           =   1215
         End
         Begin TrueDBGrid80.TDBGrid dbStatus 
            Height          =   315
            Index           =   0
            Left            =   2160
            TabIndex        =   63
            Top             =   2820
            Width           =   3495
            _ExtentX        =   6165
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
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=1"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
            Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
            _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
            _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
            _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
            _StyleDefs(36)  =   "Named:id=29:Normal"
            _StyleDefs(37)  =   ":id=29,.parent=0"
            _StyleDefs(38)  =   "Named:id=30:Heading"
            _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(40)  =   ":id=30,.wraptext=-1"
            _StyleDefs(41)  =   "Named:id=31:Footing"
            _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(43)  =   "Named:id=32:Selected"
            _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(45)  =   "Named:id=33:Caption"
            _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(47)  =   "Named:id=34:HighlightRow"
            _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(49)  =   "Named:id=35:EvenRow"
            _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(51)  =   "Named:id=36:OddRow"
            _StyleDefs(52)  =   ":id=36,.parent=29"
            _StyleDefs(53)  =   "Named:id=309:RecordSelector"
            _StyleDefs(54)  =   ":id=309,.parent=30"
            _StyleDefs(55)  =   "Named:id=316:FilterBar"
            _StyleDefs(56)  =   ":id=316,.parent=29"
         End
         Begin MSComctlLib.Toolbar tbrInterpolatePlannedTD 
            Height          =   390
            Left            =   3450
            TabIndex        =   168
            Top             =   630
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   688
            ButtonWidth     =   609
            ButtonHeight    =   582
            AllowCustomize  =   0   'False
            Wrappable       =   0   'False
            _Version        =   393216
            BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
               NumButtons      =   1
               BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
                  Object.ToolTipText     =   "Interpolate Depth"
               EndProperty
            EndProperty
         End
         Begin MSComctlLib.Toolbar tbrInterpolatePostDrillTD 
            Height          =   390
            Left            =   3450
            TabIndex        =   169
            Top             =   1710
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   688
            ButtonWidth     =   609
            ButtonHeight    =   582
            AllowCustomize  =   0   'False
            Wrappable       =   0   'False
            _Version        =   393216
            BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
               NumButtons      =   1
               BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
                  Object.ToolTipText     =   "Interpolate Depth"
               EndProperty
            EndProperty
         End
         Begin MSComctlLib.Toolbar tbrInterpolateLoggerTD 
            Height          =   390
            Left            =   3450
            TabIndex        =   174
            Top             =   2430
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   688
            ButtonWidth     =   609
            ButtonHeight    =   582
            AllowCustomize  =   0   'False
            Wrappable       =   0   'False
            _Version        =   393216
            BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
               NumButtons      =   1
               BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
                  Object.ToolTipText     =   "Interpolate Depth"
               EndProperty
            EndProperty
         End
         Begin VB.Label lblLogger_TD 
            Alignment       =   1  'Right Justify
            Caption         =   "Logger's TD (x MD)"
            Height          =   255
            Left            =   150
            TabIndex        =   176
            Top             =   2160
            Width           =   1905
         End
         Begin VB.Label lblLogger_TVDSS 
            Alignment       =   1  'Right Justify
            Caption         =   "Logger's TD (x TVDSS)"
            Height          =   255
            Left            =   180
            TabIndex        =   175
            Top             =   2520
            Width           =   1905
         End
         Begin VB.Label lblPlanned_TD 
            Alignment       =   1  'Right Justify
            Caption         =   "Planned TD (x MD)"
            Height          =   255
            Left            =   180
            TabIndex        =   143
            Top             =   360
            Width           =   1935
         End
         Begin VB.Label lblPlanned_TVDSS 
            Alignment       =   1  'Right Justify
            Caption         =   "Planned TD (x TVDSS)"
            Height          =   255
            Left            =   150
            TabIndex        =   142
            Top             =   720
            Width           =   1935
         End
         Begin VB.Label lblPlugback_TD_MD 
            Alignment       =   1  'Right Justify
            Caption         =   "Plugback TD (x MD)"
            Height          =   255
            Left            =   150
            TabIndex        =   141
            Top             =   1080
            Width           =   1935
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            Caption         =   "Current Status"
            Height          =   255
            Left            =   150
            TabIndex        =   130
            Top             =   2880
            Width           =   1905
         End
         Begin VB.Label lblPost_Drill_TVDSS 
            Alignment       =   1  'Right Justify
            Caption         =   "Driller's TD (x TVDSS)"
            Height          =   255
            Left            =   180
            TabIndex        =   129
            Top             =   1800
            Width           =   1905
         End
         Begin VB.Label lblPost_Drill_TD 
            Alignment       =   1  'Right Justify
            Caption         =   "Driller's TD (x MD)"
            Height          =   255
            Left            =   150
            TabIndex        =   128
            Top             =   1440
            Width           =   1905
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Objectives"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2145
         Left            =   -74880
         TabIndex        =   122
         Top             =   960
         Width           =   8775
         Begin VB.TextBox txtObj 
            DataField       =   "Primary Objective"
            Height          =   315
            HelpContextID   =   520
            Index           =   1
            Left            =   2160
            MaxLength       =   75
            TabIndex        =   55
            Tag             =   "Primary Objective"
            Top             =   720
            Width           =   6375
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Play Type"
            Height          =   315
            HelpContextID   =   500
            Index           =   3
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   57
            Tag             =   "Play type"
            Top             =   1440
            Width           =   6375
         End
         Begin VB.TextBox txtObj 
            DataField       =   "Secondary Objective"
            Height          =   315
            HelpContextID   =   510
            Index           =   2
            Left            =   2160
            MaxLength       =   75
            TabIndex        =   56
            Tag             =   "Secondary Objective"
            Top             =   1080
            Width           =   6375
         End
         Begin TrueDBGrid80.TDBGrid dbStatus 
            Height          =   315
            Index           =   1
            Left            =   2160
            TabIndex        =   54
            Top             =   360
            Width           =   3495
            _ExtentX        =   6165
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
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=1"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
            Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
            _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
            _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
            _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
            _StyleDefs(36)  =   "Named:id=29:Normal"
            _StyleDefs(37)  =   ":id=29,.parent=0"
            _StyleDefs(38)  =   "Named:id=30:Heading"
            _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(40)  =   ":id=30,.wraptext=-1"
            _StyleDefs(41)  =   "Named:id=31:Footing"
            _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(43)  =   "Named:id=32:Selected"
            _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(45)  =   "Named:id=33:Caption"
            _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(47)  =   "Named:id=34:HighlightRow"
            _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(49)  =   "Named:id=35:EvenRow"
            _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(51)  =   "Named:id=36:OddRow"
            _StyleDefs(52)  =   ":id=36,.parent=29"
            _StyleDefs(53)  =   "Named:id=309:RecordSelector"
            _StyleDefs(54)  =   ":id=309,.parent=30"
            _StyleDefs(55)  =   "Named:id=316:FilterBar"
            _StyleDefs(56)  =   ":id=316,.parent=29"
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            Caption         =   "Play Type"
            Height          =   255
            Left            =   150
            TabIndex        =   127
            Top             =   1500
            Width           =   1935
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            Caption         =   "Secondary Objective"
            Height          =   255
            Left            =   150
            TabIndex        =   126
            Top             =   1140
            Width           =   1935
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            Caption         =   "Primary Objective"
            Height          =   255
            Left            =   150
            TabIndex        =   125
            Top             =   780
            Width           =   1935
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Caption         =   "Well Purpose"
            Height          =   255
            Left            =   150
            TabIndex        =   124
            Top             =   420
            Width           =   1935
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Elevations"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1995
         Left            =   -74880
         TabIndex        =   115
         Top             =   4350
         Width           =   8775
         Begin VB.PictureBox Frame4Pic 
            BorderStyle     =   0  'None
            Height          =   285
            Left            =   2970
            ScaleHeight     =   285
            ScaleWidth      =   3015
            TabIndex        =   154
            TabStop         =   0   'False
            Top             =   150
            Width           =   3015
            Begin VB.OptionButton optOffShore 
               Caption         =   "On-Shore"
               Height          =   285
               Index           =   0
               Left            =   0
               TabIndex        =   156
               Top             =   0
               Width           =   1125
            End
            Begin VB.OptionButton optOffShore 
               Caption         =   "Off-Shore"
               Height          =   285
               Index           =   1
               Left            =   1800
               TabIndex        =   155
               Top             =   0
               Width           =   1125
            End
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Water Depth"
            Height          =   315
            HelpContextID   =   530
            Index           =   11
            Left            =   2160
            TabIndex        =   45
            Tag             =   "Water Depth"
            Top             =   1560
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "GL Elevation"
            Height          =   315
            HelpContextID   =   540
            Index           =   10
            Left            =   2160
            TabIndex        =   146
            Tag             =   "Grounf Level Elevation"
            Top             =   1560
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdShowService 
            Enabled         =   0   'False
            Height          =   255
            Left            =   8280
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   870
            UseMaskColor    =   -1  'True
            Width           =   255
         End
         Begin VB.TextBox txtService 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   6120
            Locked          =   -1  'True
            TabIndex        =   48
            Top             =   840
            Width           =   2445
         End
         Begin VB.TextBox txtGeo 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Rig Name"
            Height          =   315
            HelpContextID   =   600
            Index           =   13
            Left            =   6120
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   53
            Tag             =   "Name of Rig"
            Top             =   1560
            Width           =   2445
         End
         Begin VB.TextBox txtGeo 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Rig KB above Datum"
            Height          =   315
            HelpContextID   =   560
            Index           =   8
            Left            =   2160
            Locked          =   -1  'True
            TabIndex        =   43
            Tag             =   "Rig KB Above Datum"
            Top             =   840
            Width           =   1305
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Seismic Reference"
            Height          =   315
            HelpContextID   =   580
            Index           =   6
            Left            =   6120
            MaxLength       =   50
            TabIndex        =   51
            Tag             =   "Seismic Reference"
            Top             =   1200
            Width           =   2445
         End
         Begin VB.TextBox txtGeo 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Rig RT above Datum"
            Height          =   315
            HelpContextID   =   550
            Index           =   9
            Left            =   2175
            Locked          =   -1  'True
            TabIndex        =   44
            Tag             =   "Rig RT above Datum"
            Top             =   1200
            Width           =   1305
         End
         Begin VB.TextBox txtGeo 
            DataField       =   "Permanent Datum"
            Height          =   315
            HelpContextID   =   570
            Index           =   7
            Left            =   2160
            TabIndex        =   42
            Tag             =   "Permanent Datum Elevation"
            Top             =   480
            Width           =   1305
         End
         Begin TrueDBGrid80.TDBGrid dbElevationType 
            Height          =   315
            Left            =   6120
            TabIndex        =   46
            Top             =   480
            Width           =   2445
            _ExtentX        =   4313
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
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=1"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
            Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
            _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
            _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
            _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
            _StyleDefs(36)  =   "Named:id=29:Normal"
            _StyleDefs(37)  =   ":id=29,.parent=0"
            _StyleDefs(38)  =   "Named:id=30:Heading"
            _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(40)  =   ":id=30,.wraptext=-1"
            _StyleDefs(41)  =   "Named:id=31:Footing"
            _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(43)  =   "Named:id=32:Selected"
            _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(45)  =   "Named:id=33:Caption"
            _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(47)  =   "Named:id=34:HighlightRow"
            _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(49)  =   "Named:id=35:EvenRow"
            _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(51)  =   "Named:id=36:OddRow"
            _StyleDefs(52)  =   ":id=36,.parent=29"
            _StyleDefs(53)  =   "Named:id=309:RecordSelector"
            _StyleDefs(54)  =   ":id=309,.parent=30"
            _StyleDefs(55)  =   "Named:id=316:FilterBar"
            _StyleDefs(56)  =   ":id=316,.parent=29"
         End
         Begin VB.Label lblElevationType 
            Alignment       =   1  'Right Justify
            Caption         =   "Permanent Datum"
            Height          =   255
            Left            =   4050
            TabIndex        =   149
            Top             =   510
            Width           =   1995
         End
         Begin VB.Label lblWater_Depth 
            Alignment       =   1  'Right Justify
            Caption         =   "Water Depth"
            Height          =   255
            Left            =   555
            TabIndex        =   148
            Top             =   1620
            Visible         =   0   'False
            Width           =   1485
         End
         Begin VB.Label lblGL_Elevation 
            Alignment       =   1  'Right Justify
            Caption         =   "GL Elevation"
            Height          =   315
            Left            =   600
            TabIndex        =   147
            Top             =   1620
            Visible         =   0   'False
            Width           =   1485
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            Caption         =   "Drilling Rig"
            Height          =   345
            Left            =   4800
            TabIndex        =   52
            Top             =   1620
            Width           =   1215
         End
         Begin VB.Label lblRig_KB_above_Datum 
            Alignment       =   1  'Right Justify
            Caption         =   "Rig KB above Datum"
            Height          =   375
            Left            =   90
            TabIndex        =   135
            Top             =   900
            Width           =   1995
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Seismic Ref."
            Height          =   255
            Left            =   5130
            TabIndex        =   50
            Top             =   1260
            Width           =   915
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Drilling Contractor"
            Height          =   225
            Left            =   4500
            TabIndex        =   47
            Top             =   900
            Width           =   1545
         End
         Begin VB.Label lblRig_RT_above_Datum 
            Alignment       =   1  'Right Justify
            Caption         =   "Rig RT above Datum "
            Height          =   375
            Left            =   90
            TabIndex        =   121
            Top             =   1260
            Width           =   1995
         End
         Begin VB.Label lblPermanent_Datum 
            Alignment       =   1  'Right Justify
            Caption         =   "Datum Elevation"
            Height          =   375
            Left            =   90
            TabIndex        =   120
            Top             =   540
            Width           =   1995
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Well Details"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3945
         Left            =   105
         TabIndex        =   0
         Top             =   510
         Width           =   8775
         Begin VB.Frame fraBatchType 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   585
            Left            =   1740
            TabIndex        =   178
            Top             =   195
            Width           =   3675
            Begin VB.OptionButton optBatchType 
               Caption         =   "Non-Batch Drilling"
               Height          =   255
               Index           =   1
               Left            =   1725
               TabIndex        =   180
               Top             =   240
               Width           =   1800
            End
            Begin VB.OptionButton optBatchType 
               Caption         =   "Batch Drilling"
               Height          =   255
               Index           =   0
               Left            =   105
               TabIndex        =   179
               Top             =   240
               Width           =   1425
            End
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Basin"
            Height          =   315
            HelpContextID   =   690
            Index           =   12
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   8
            Tag             =   "Basin"
            Top             =   3315
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Licence Number"
            Height          =   315
            HelpContextID   =   670
            Index           =   11
            Left            =   5970
            MaxLength       =   50
            TabIndex        =   14
            Tag             =   "Permit Liscence Number"
            Top             =   3315
            Width           =   2385
         End
         Begin VB.CommandButton cmdPlatformSlot 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   8370
            MaskColor       =   &H00FF00FF&
            Style           =   1  'Graphical
            TabIndex        =   167
            Top             =   810
            UseMaskColor    =   -1  'True
            Width           =   285
         End
         Begin VB.TextBox txtWell 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Field"
            Height          =   315
            HelpContextID   =   700
            Index           =   10
            Left            =   5970
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   165
            Tag             =   "Field Name"
            Top             =   795
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Contract Operator"
            Height          =   315
            HelpContextID   =   710
            Index           =   1
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Contract Operator"
            Top             =   1515
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Field"
            Height          =   315
            HelpContextID   =   700
            Index           =   2
            Left            =   5970
            MaxLength       =   50
            TabIndex        =   9
            Tag             =   "Field Name"
            Top             =   1515
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Field"
            Height          =   315
            HelpContextID   =   700
            Index           =   9
            Left            =   5970
            MaxLength       =   50
            TabIndex        =   10
            Tag             =   "Field Name"
            Top             =   1875
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Licence Number"
            Height          =   315
            HelpContextID   =   670
            Index           =   8
            Left            =   5970
            MaxLength       =   50
            TabIndex        =   12
            Tag             =   "Permit Liscence Number"
            Top             =   2595
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Field"
            Height          =   315
            HelpContextID   =   700
            Index           =   7
            Left            =   5970
            MaxLength       =   20
            TabIndex        =   11
            Tag             =   "Field Name"
            Top             =   2235
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "State"
            Height          =   315
            HelpContextID   =   690
            Index           =   6
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "State"
            Top             =   2955
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "State"
            Height          =   315
            HelpContextID   =   690
            Index           =   3
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   6
            Tag             =   "State"
            Top             =   2595
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Well"
            Height          =   315
            HelpContextID   =   650
            Index           =   0
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   2
            Tag             =   "Enter Well Name"
            Top             =   1155
            Width           =   2385
         End
         Begin VB.TextBox txtWellType 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   5970
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   75
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1155
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "Licence Number"
            Height          =   315
            HelpContextID   =   670
            Index           =   4
            Left            =   5970
            MaxLength       =   50
            TabIndex        =   13
            Tag             =   "Permit Liscence Number"
            Top             =   2955
            Width           =   2385
         End
         Begin VB.TextBox txtWell 
            DataField       =   "State"
            Height          =   315
            HelpContextID   =   690
            Index           =   5
            Left            =   1740
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "State"
            Top             =   2235
            Width           =   2385
         End
         Begin TrueDBGrid80.TDBGrid dbCountry 
            Height          =   315
            Left            =   1740
            TabIndex        =   4
            Top             =   1875
            Width           =   2385
            _ExtentX        =   4207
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
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=1"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
            Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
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
            MultipleLines   =   0
            EmptyRows       =   -1  'True
            CellTips        =   1
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
            _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
            _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
            _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
            _StyleDefs(36)  =   "Named:id=29:Normal"
            _StyleDefs(37)  =   ":id=29,.parent=0"
            _StyleDefs(38)  =   "Named:id=30:Heading"
            _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(40)  =   ":id=30,.wraptext=-1"
            _StyleDefs(41)  =   "Named:id=31:Footing"
            _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(43)  =   "Named:id=32:Selected"
            _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(45)  =   "Named:id=33:Caption"
            _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(47)  =   "Named:id=34:HighlightRow"
            _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(49)  =   "Named:id=35:EvenRow"
            _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(51)  =   "Named:id=36:OddRow"
            _StyleDefs(52)  =   ":id=36,.parent=29"
            _StyleDefs(53)  =   "Named:id=309:RecordSelector"
            _StyleDefs(54)  =   ":id=309,.parent=30"
            _StyleDefs(55)  =   "Named:id=316:FilterBar"
            _StyleDefs(56)  =   ":id=316,.parent=29"
         End
         Begin TrueDBGrid80.TDBGrid dbProjects 
            Height          =   315
            Left            =   1740
            TabIndex        =   1
            Top             =   795
            Width           =   2385
            _ExtentX        =   4207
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
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=1"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1746"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1667"
            Splits(0)._ColumnProps(4)=   "Column(0).Button=1"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(0).AutoDropDown=1"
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
            HeadLines       =   1
            FootLines       =   1
            TabAcrossSplits =   -1  'True
            MultipleLines   =   0
            CellTips        =   1
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
            _StyleDefs(9)   =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
            _StyleDefs(19)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
            _StyleDefs(20)  =   "Splits(0).Style:id=21,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=38,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=23,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
            _StyleDefs(36)  =   "Named:id=29:Normal"
            _StyleDefs(37)  =   ":id=29,.parent=0"
            _StyleDefs(38)  =   "Named:id=30:Heading"
            _StyleDefs(39)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(40)  =   ":id=30,.wraptext=-1"
            _StyleDefs(41)  =   "Named:id=31:Footing"
            _StyleDefs(42)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(43)  =   "Named:id=32:Selected"
            _StyleDefs(44)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(45)  =   "Named:id=33:Caption"
            _StyleDefs(46)  =   ":id=33,.parent=30,.alignment=2"
            _StyleDefs(47)  =   "Named:id=34:HighlightRow"
            _StyleDefs(48)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(49)  =   "Named:id=35:EvenRow"
            _StyleDefs(50)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
            _StyleDefs(51)  =   "Named:id=36:OddRow"
            _StyleDefs(52)  =   ":id=36,.parent=29"
            _StyleDefs(53)  =   "Named:id=309:RecordSelector"
            _StyleDefs(54)  =   ":id=309,.parent=30"
            _StyleDefs(55)  =   "Named:id=316:FilterBar"
            _StyleDefs(56)  =   ":id=316,.parent=29"
         End
         Begin VB.Label Label50 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Batch Type"
            Height          =   375
            Left            =   570
            TabIndex        =   177
            Top             =   435
            Width           =   1095
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Basin"
            Height          =   375
            Left            =   360
            TabIndex        =   171
            Top             =   3375
            Width           =   1305
         End
         Begin VB.Label Label48 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Permit"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4680
            TabIndex        =   170
            Top             =   3375
            Width           =   1155
         End
         Begin VB.Label Label47 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Platform Slot"
            Height          =   195
            Left            =   4950
            TabIndex        =   166
            Top             =   855
            Width           =   885
         End
         Begin VB.Label Label46 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Project"
            Height          =   375
            Left            =   570
            TabIndex        =   164
            Top             =   855
            Width           =   1095
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Operator"
            Height          =   375
            Left            =   90
            TabIndex        =   69
            Top             =   1575
            Width           =   1575
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Field"
            Height          =   375
            Left            =   4620
            TabIndex        =   76
            Top             =   1575
            Width           =   1215
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "API"
            Height          =   375
            Left            =   4620
            TabIndex        =   79
            Top             =   2655
            Width           =   1215
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "UWI"
            Height          =   375
            Left            =   4620
            TabIndex        =   78
            Top             =   2295
            Width           =   1215
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Location"
            Height          =   375
            Left            =   4620
            TabIndex        =   77
            Top             =   1935
            Width           =   1215
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Province"
            Height          =   375
            Left            =   360
            TabIndex        =   73
            Top             =   3015
            Width           =   1305
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "County"
            Height          =   375
            Left            =   360
            TabIndex        =   72
            Top             =   2655
            Width           =   1305
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Hole"
            Height          =   375
            Left            =   5340
            TabIndex        =   74
            Top             =   1215
            Width           =   495
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Country"
            Height          =   375
            Left            =   360
            TabIndex        =   70
            Top             =   1935
            Width           =   1305
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "State"
            Height          =   375
            Left            =   360
            TabIndex        =   71
            Top             =   2295
            Width           =   1305
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Licence  Number"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4320
            TabIndex        =   80
            Top             =   3015
            Width           =   1515
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Well"
            Height          =   375
            Left            =   570
            TabIndex        =   68
            Top             =   1215
            Width           =   1095
         End
      End
      Begin VB.Frame frmDates 
         Caption         =   "Well Dates"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2955
         HelpContextID   =   720
         Left            =   150
         TabIndex        =   81
         Top             =   4560
         Width           =   4815
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   0
            Left            =   2070
            TabIndex        =   183
            Top             =   675
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   1
            Left            =   2100
            TabIndex        =   184
            Top             =   1005
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   3
            Left            =   2085
            TabIndex        =   185
            ToolTipText     =   "Tick checkbox to select date"
            Top             =   1740
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   5
            Left            =   2085
            TabIndex        =   186
            Top             =   2115
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   6
            Left            =   2085
            TabIndex        =   187
            Top             =   2475
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   4
            Left            =   2055
            TabIndex        =   188
            Top             =   315
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   315
            Index           =   2
            Left            =   2070
            TabIndex        =   189
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd-MMM-yyyy HH:mm"
            DateIsNull      =   -1  'True
            Format          =   67239939
            CurrentDate     =   36710
         End
         Begin VB.Label Label51 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time Off Location"
            Height          =   375
            Left            =   120
            TabIndex        =   181
            Top             =   2520
            Width           =   1815
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time Off Contract"
            Height          =   375
            Left            =   120
            TabIndex        =   145
            Top             =   2190
            Width           =   1815
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time on Contract"
            Height          =   375
            Left            =   120
            TabIndex        =   144
            Top             =   390
            Width           =   1815
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time TD Reached"
            Height          =   375
            Left            =   120
            TabIndex        =   84
            Top             =   1470
            Width           =   1815
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time Rig Released"
            Height          =   375
            Left            =   90
            TabIndex        =   85
            Top             =   1830
            Width           =   1845
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            Caption         =   "Spud Date/Time"
            Height          =   375
            Left            =   600
            TabIndex        =   83
            Top             =   1110
            Width           =   1335
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Date/Time on Location"
            Height          =   375
            Left            =   120
            TabIndex        =   82
            Top             =   750
            Width           =   1815
         End
      End
   End
   Begin MSComDlg.CommonDialog dlgCommon 
      Left            =   60
      Top             =   2580
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Open / Save *.RTF Files"
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      HelpContextID   =   210
      Left            =   9510
      TabIndex        =   67
      Tag             =   "Cancel - Will delete all entered data."
      Top             =   6810
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "Add/Edit Well Info"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4785
      Left            =   9300
      TabIndex        =   104
      Top             =   810
      Width           =   1875
      Begin VB.CommandButton cmdDateandCost 
         Caption         =   "&Date and Cost"
         Height          =   375
         Left            =   225
         TabIndex        =   182
         Top             =   4185
         Width           =   1455
      End
      Begin VB.PictureBox Frame1Pic 
         BorderStyle     =   0  'None
         Height          =   3825
         Left            =   210
         ScaleHeight     =   3825
         ScaleWidth      =   1515
         TabIndex        =   153
         TabStop         =   0   'False
         Top             =   360
         Width           =   1515
         Begin VB.CommandButton cmdPlatforms 
            Caption         =   "P&latform..."
            Enabled         =   0   'False
            Height          =   375
            Left            =   0
            TabIndex        =   113
            Top             =   3840
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.CommandButton btnCasings 
            Caption         =   "&Casing/Hole..."
            Height          =   375
            HelpContextID   =   310
            Left            =   0
            TabIndex        =   108
            Tag             =   "Open Casing Dialog Box"
            Top             =   1440
            Width           =   1455
         End
         Begin VB.CommandButton btnPlugs 
            Caption         =   "&Plugs..."
            Height          =   375
            HelpContextID   =   300
            Left            =   0
            TabIndex        =   109
            Tag             =   "Open Plug Dialog Box"
            Top             =   1920
            Width           =   1455
         End
         Begin VB.CommandButton btnInterests 
            Caption         =   "&Interests..."
            Height          =   375
            HelpContextID   =   290
            Left            =   0
            TabIndex        =   105
            Tag             =   "Open Interests Dialog Box"
            Top             =   0
            Width           =   1455
         End
         Begin VB.CommandButton btnTargets 
            Caption         =   "&Targets..."
            Height          =   375
            HelpContextID   =   280
            Left            =   0
            TabIndex        =   107
            Tag             =   "Open Target Dialog Box"
            Top             =   960
            Width           =   1455
         End
         Begin VB.CommandButton btnFormation 
            Caption         =   "&Formation Tops..."
            Height          =   375
            HelpContextID   =   270
            Left            =   0
            TabIndex        =   106
            Tag             =   "Open Formation Tops Dialog Box"
            Top             =   480
            Width           =   1455
         End
         Begin VB.CommandButton cmdPersonnel 
            Caption         =   "P&ersonnel"
            Height          =   375
            Left            =   0
            TabIndex        =   110
            Top             =   2400
            Width           =   1455
         End
         Begin VB.CommandButton btnContractors 
            Caption         =   "C&ontractors"
            Height          =   375
            Left            =   0
            TabIndex        =   111
            Top             =   2880
            Width           =   1455
         End
         Begin VB.CommandButton cmdSideTrack 
            Caption         =   "&Sidetracks..."
            Height          =   375
            Left            =   0
            TabIndex        =   112
            Top             =   3360
            Width           =   1455
         End
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Close"
      Height          =   375
      HelpContextID   =   320
      Left            =   9525
      TabIndex        =   66
      Tag             =   "Validate the data entered and save to Database."
      Top             =   6330
      Width           =   1455
   End
   Begin ComCtl3.CoolBar CoolBar1 
      Align           =   1  'Align Top
      Height          =   375
      Left            =   0
      TabIndex        =   137
      Top             =   0
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   661
      BandCount       =   1
      VariantHeight   =   0   'False
      _CBWidth        =   11280
      _CBHeight       =   375
      _Version        =   "6.7.9816"
      Child1          =   "tlbGeoSummary"
      MinHeight1      =   315
      Width1          =   1860
      NewRow1         =   0   'False
      AllowVertical1  =   0   'False
      Begin MSComctlLib.Toolbar tlbGeoSummary 
         Height          =   315
         Left            =   30
         TabIndex        =   138
         Top             =   30
         Width           =   11160
         _ExtentX        =   19685
         _ExtentY        =   556
         ButtonWidth     =   609
         ButtonHeight    =   556
         Wrappable       =   0   'False
         Style           =   1
         ImageList       =   "ImageList1"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   13
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnOpenFile"
               Object.ToolTipText     =   "Open File"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnSaveFile"
               Object.ToolTipText     =   "Save File"
               ImageIndex      =   2
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCut"
               Object.ToolTipText     =   "Cut"
               ImageIndex      =   3
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnCopy"
               Object.ToolTipText     =   "Copy"
               ImageIndex      =   4
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnPaste"
               Object.ToolTipText     =   "Paste"
               ImageIndex      =   5
            EndProperty
            BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnBold"
               Object.ToolTipText     =   "Bold"
               ImageIndex      =   6
            EndProperty
            BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnItalic"
               Object.ToolTipText     =   "Italic"
               ImageIndex      =   7
            EndProperty
            BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnUnder"
               Object.ToolTipText     =   "Underline"
               ImageIndex      =   8
            EndProperty
            BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnFont"
               Object.ToolTipText     =   "Font Formatting"
               ImageIndex      =   9
            EndProperty
            BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "btnRefresh"
               Object.ToolTipText     =   "Refresh"
               ImageIndex      =   10
            EndProperty
         EndProperty
      End
   End
   Begin TrueDBGrid80.TDBGrid dbService 
      Height          =   1335
      Left            =   0
      TabIndex        =   136
      Top             =   5430
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   2355
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ContractorTypeLinkID"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Company"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Service"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=3572"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3493"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=3572"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=3493"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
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
      Enabled         =   0   'False
      HeadLines       =   1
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Named:id=29:Normal"
      _StyleDefs(43)  =   ":id=29,.parent=0"
      _StyleDefs(44)  =   "Named:id=30:Heading"
      _StyleDefs(45)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(46)  =   ":id=30,.wraptext=-1"
      _StyleDefs(47)  =   "Named:id=31:Footing"
      _StyleDefs(48)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(49)  =   "Named:id=32:Selected"
      _StyleDefs(50)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(51)  =   "Named:id=33:Caption"
      _StyleDefs(52)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(53)  =   "Named:id=34:HighlightRow"
      _StyleDefs(54)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(55)  =   "Named:id=35:EvenRow"
      _StyleDefs(56)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(57)  =   "Named:id=36:OddRow"
      _StyleDefs(58)  =   ":id=36,.parent=29"
      _StyleDefs(59)  =   "Named:id=55:RecordSelector"
      _StyleDefs(60)  =   ":id=55,.parent=30"
      _StyleDefs(61)  =   "Named:id=58:FilterBar"
      _StyleDefs(62)  =   ":id=58,.parent=29"
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   7830
      MaskColor       =   &H00FF00FF&
      Style           =   1  'Graphical
      TabIndex        =   150
      Top             =   450
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDocs 
      Height          =   375
      Left            =   8310
      MaskColor       =   &H00FF00FF&
      Style           =   1  'Graphical
      TabIndex        =   151
      Top             =   450
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdDiscuss 
      Height          =   375
      Left            =   8790
      MaskColor       =   &H00FF00FF&
      Style           =   1  'Graphical
      TabIndex        =   152
      Top             =   450
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin TrueDBGrid80.TDBDropDown tddEllipsoid 
      Height          =   2265
      Left            =   0
      TabIndex        =   139
      Top             =   0
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   3995
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Ellipsoid_id"
      Columns(0).DataField=   "ub_grid1"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Datum_Id"
      Columns(1).DataField=   "ub_grid2"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Major Axis"
      Columns(2).DataField=   "ub_grid3"
      Columns(2).NumberFormat=   "0.0"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Minor Axis"
      Columns(3).DataField=   "ub_grid4"
      Columns(3).NumberFormat=   "0.0"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Ellipsoid"
      Columns(4).DataField=   "ub_grid5"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Datum"
      Columns(5).DataField=   "ub_grid6"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Visible=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=1879"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1799"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=1693"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1614"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3).Visible=0"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=5768"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=5689"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(30)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(31)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(33)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(5).Order=6"
      Splits.Count    =   1
      AllowRowSizing  =   0   'False
      Appearance      =   1
      BorderStyle     =   1
      ColumnHeaders   =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      Enabled         =   -1  'True
      HeadLines       =   1
      RowDividerStyle =   2
      LayoutName      =   ""
      LayoutFileName  =   ""
      LayoutURL       =   ""
      EmptyRows       =   0   'False
      ListField       =   "Ellipsoid"
      DataField       =   "Ellipsoid"
      IntegralHeight  =   0   'False
      FetchRowStyle   =   0   'False
      AlternatingRowStyle=   0   'False
      ColumnFooters   =   0   'False
      FootLines       =   1
      DeadAreaBackColor=   13160660
      ValueTranslate  =   0   'False
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=53,.parent=2,.namedParent=55"
      _StyleDefs(17)  =   "FilterBarStyle:id=56,.parent=1,.namedParent=58"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=54,.parent=53"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=57,.parent=56"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=52,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=49,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=50,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=51,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=40,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=37,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=38,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=39,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=24,.parent=11"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=12"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=15"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=28,.parent=11"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=12"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=15"
      _StyleDefs(54)  =   "Named:id=29:Normal"
      _StyleDefs(55)  =   ":id=29,.parent=0"
      _StyleDefs(56)  =   "Named:id=30:Heading"
      _StyleDefs(57)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(58)  =   ":id=30,.wraptext=-1"
      _StyleDefs(59)  =   "Named:id=31:Footing"
      _StyleDefs(60)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(61)  =   "Named:id=32:Selected"
      _StyleDefs(62)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(63)  =   "Named:id=33:Caption"
      _StyleDefs(64)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(65)  =   "Named:id=34:HighlightRow"
      _StyleDefs(66)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(67)  =   "Named:id=35:EvenRow"
      _StyleDefs(68)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(69)  =   "Named:id=36:OddRow"
      _StyleDefs(70)  =   ":id=36,.parent=29"
      _StyleDefs(71)  =   "Named:id=55:RecordSelector"
      _StyleDefs(72)  =   ":id=55,.parent=30"
      _StyleDefs(73)  =   "Named:id=58:FilterBar"
      _StyleDefs(74)  =   ":id=58,.parent=29"
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":0132
            Key             =   "imgOpen"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":0674
            Key             =   "imgSave"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":0BB6
            Key             =   "imgCut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":10F8
            Key             =   "imgCopy"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":163A
            Key             =   "imgPaste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":1B7C
            Key             =   "imgBold"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":1C8E
            Key             =   "imgItalic"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":1DA0
            Key             =   "imgUnder"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":1EB2
            Key             =   "imgFont"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Welledit.frx":1FC4
            Key             =   "imgSaveScroll"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmWellEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim Value
   Dim index
#End If

Const CASINGTABLEMAXROWS = 10

Private ThisModule As String
Public Retval As Integer
Public rs_WDS As ADODB.Recordset
Public cu As UOM

Dim xCountry As XArrayDB
Dim xStatus As XArrayDB
Dim xPurpose As XArrayDB
Dim xElevation As XArrayDB
Dim xProject As XArrayDB

Dim xDatum As XArrayDB
Dim xSpheroid As XArrayDB
Dim xServ As XArrayDB

Private bKeepOpenService As Boolean

Dim sParentHoleID As String
Dim lSidetrack As Long
Dim sSelectedProject As String

Public rs_RBRTDatum As ADODB.Recordset

Dim bCancelPressed As Boolean

Dim ValidError As Boolean
Dim bWellLinkedToSlot As Boolean

Const PlatformSlot_1 = "syncdata"
Const PlatformSlot_2 = "slotdata"

Public NewWell As Boolean


Private Sub CheckGeo()
  
If bWellLinkedToSlot Then
   Exit Sub
End If

  cmdUtm2Geo.Enabled = IsNumeric(txtGeo(2)) And _
    IsNumeric(txtGeo(3)) And IsNumeric(txtGeo(12)) And _
    Len(Trim(cboNHemi)) > 0 And _
    Not IsNull(rs_WDS!Ellipsoid_Id) And Not IsNull(rs_WDS!Datum_id)
  cmdUtm2Geo.Enabled = cmdUtm2Geo.Enabled And Current.Project.UTMZone
     
  cmdGeo2Utm.Enabled = _
    IsNumeric(txtGeo(0)) And IsNumeric(txtGeo(15)) And _
    IsNumeric(txtGeo(17)) And IsNumeric(txtGeo(1)) And _
    IsNumeric(txtGeo(14)) And IsNumeric(txtGeo(16)) And _
    Not IsNull(rs_WDS!Ellipsoid_Id) And Not IsNull(rs_WDS!Datum_id) And _
    Len(Trim(cboHemi)) > 0 And Len(Trim(cboMeri)) > 0
  cmdGeo2Utm.Enabled = cmdGeo2Utm.Enabled And Current.Project.UTMZone
End Sub



Private Sub Initialise()

Const dflt_Datum_Id = 65
Const dflt_Ellipsoid_Id = 12

'Const dflt_Country_Id = "au"
Dim dflt_Country_Id As String
Dim dflt_CountryName As String

Dim i As Long
Dim sSql As String
Dim sDateDiff As String
Dim rs As ADODB.Recordset
Dim X As Variant

Dim cItem As TrueDBGrid80.ValueItem
Dim oLocaleSettings  As PDSILocaleSettings.LocaleSettings
Dim bLinkedSlot As Boolean
Dim oRS As ADODB.Recordset

    On Error GoTo err_handler
    
    
    
    Set oLocaleSettings = New PDSILocaleSettings.LocaleSettings
    dflt_CountryName = oLocaleSettings.NativeCountryName
    ReleaseObject oLocaleSettings
 
'    Set ors = New ADODB.Recordset
'    RWEB_Open
'    On Error Resume Next
'    sSql = "SELECT Country_ID FROM LU_Country WHERE Country=" & SqlChar(dflt_CountryName)
'    ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    If ors.State = adStateOpen Then
'      If Not ors.EOF Then
'         If Not IsNull(ors.fields("Country_ID").Value) Then
'            dflt_Country_Id = ors.fields("Country_ID").Value
'         End If
'      End If
'    End If
'    On Error GoTo err_handler
'    RWEB_Close
'    ReleaseObject ors
    
    'YFC 20240108 Update Methode GetDisconnectedRecordset
    sSql = "SELECT Country_ID FROM LU_Country WHERE Country=" & SqlChar(dflt_CountryName)
    Set oRS = New ADODB.Recordset
    Set oRS = GetDisconnectedRecordset(sSql)
    If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         If Not IsNull(oRS.Fields("Country_ID").Value) Then
            dflt_Country_Id = oRS.Fields("Country_ID").Value
         End If
      End If
    End If
    
'    Set rs_WDS = New ADODB.Recordset
'    RWEB_Open
'    sSql = "SELECT * FROM Well_Table " _
'        & " WHERE Seq = " & SqlChar(Current.Well.ID)
'    rs_WDS.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'    rs_WDS.Properties("Update Criteria") = adCriteriaKey
'    If rs_WDS.RecordCount = 0 Then
'        MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
'        Exit Sub
'    End If
'    Set rs_WDS.ActiveConnection = Nothing
'    RWEB_Close
    
    'YFC 20240108 Update Methode GetDisconnectedRecordset
    sSql = "SELECT * FROM Well_Table " _
        & " WHERE Seq = " & SqlChar(Current.Well.ID)
    Set rs_WDS = New ADODB.Recordset
    Set rs_WDS = GetDisconnectedRecordset(sSql)
    rs_WDS.Properties("Update Criteria") = adCriteriaKey
    If rs_WDS.RecordCount = 0 Then
        MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
        Exit Sub
    End If
        
    bWellLinkedToSlot = IIf(IsNull(rs_WDS.Fields("Slot_ID").Value), False, True)
    
'   set default country
    If IsNull(rs_WDS.Fields("Country_Id")) Then rs_WDS.Fields("Country_Id") = dflt_Country_Id
    
'   set defaults for current spheroid
    If IsNull(rs_WDS.Fields("Ellipsoid_Id")) Then rs_WDS.Fields("Ellipsoid_Id") = dflt_Ellipsoid_Id
    If IsNull(rs_WDS.Fields("Datum_Id")) Then rs_WDS.Fields("Datum_Id") = dflt_Datum_Id
    
'   set spheroid dropdown
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = "SELECT LU_Geodetic_Ellipsoid.Ellipsoid_id, LU_Geodetic_Datum.Datum_Id, "
      sSql = sSql & " LU_Geodetic_Ellipsoid.MajorSemi_Axis, LU_Geodetic_Ellipsoid.MinorSemi_Axis, "
      sSql = sSql & " LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum "
      sSql = sSql & " FROM LU_Geodetic_Ellipsoid, LU_Geodetic_Datum "
      sSql = sSql & " WHERE  LU_Geodetic_Ellipsoid.Ellipsoid_id = LU_Geodetic_Datum.Ellipsoid_Id "
      sSql = sSql & " ORDER BY LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum "
   Else
      sSql = "SELECT LU_Geodetic_Ellipsoid.Ellipsoid_id, LU_Geodetic_Datum.Datum_Id, " _
          & " LU_Geodetic_Ellipsoid.MajorSemi_Axis, LU_Geodetic_Ellipsoid.MinorSemi_Axis, " _
          & " LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum " _
          & " FROM LU_Geodetic_Ellipsoid INNER JOIN LU_Geodetic_Datum ON " _
          & "   LU_Geodetic_Ellipsoid.Ellipsoid_id = LU_Geodetic_Datum.Ellipsoid_Id " _
          & " ORDER BY LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum"
   End If
   
   
    
   Call getRefreshDrillingChoice
   
    
   
'    Set rs = New ADODB.Recordset
'    rs.CursorLocation = adUseClient
'    RWEB_Open
'    rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
    
    'YFC 20240108 Update Methode GetDisconnectedRecordset
    Set rs = New ADODB.Recordset
    Set rs = GetDisconnectedRecordset(sSql)
   
    Set xSpheroid = New XArrayDB
    xSpheroid.ReDim 0, 0, 0, 5
  
    If rs.RecordCount > 0 Then
        'cboSpheroid.Column() = rs.GetRows
        
        rs.MoveFirst
        i = 0
        Do While Not rs.EOF
            xSpheroid(i, 0) = rs.Fields("Ellipsoid_id").Value
            xSpheroid(i, 1) = rs.Fields("Datum_Id").Value
            xSpheroid(i, 2) = rs.Fields("MajorSemi_Axis").Value
            xSpheroid(i, 3) = rs.Fields("MinorSemi_Axis").Value
            xSpheroid(i, 4) = rs.Fields("Ellipsoid").Value
            xSpheroid(i, 5) = rs.Fields("Geodetic_Datum").Value
            rs.MoveNext
            If Not rs.EOF Then
                i = i + 1
                xSpheroid.AppendRows 1
            End If
        Loop
    End If
    
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set tddEllipsoid.Array = xSpheroid
    tddEllipsoid.DataField = tddEllipsoid.Columns(4)
    
    Set xDatum = New XArrayDB
    xDatum.ReDim 1, 1, 0, 5
    
    
    If Not IsNull(rs_WDS.Fields("Ellipsoid_Id").Value) _
      And Not IsNull(rs_WDS.Fields("Datum_Id").Value) _
    Then
      i = 0
      If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
         i = xSpheroid.Find(0, 0, CStr(rs_WDS.Fields("Ellipsoid_Id").Value))
      Else
         i = xSpheroid.Find(0, 0, rs_WDS.Fields("Ellipsoid_Id").Value)
      End If
      If i >= 0 Then
         xDatum(1, 0) = xSpheroid(i, 4)
         If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            i = xSpheroid.Find(i, 1, CStr(rs_WDS.Fields("Datum_Id").Value))
         Else
            i = xSpheroid.Find(i, 1, rs_WDS.Fields("Datum_Id").Value)
         End If
         If i >= 0 Then
            xDatum(1, 1) = xSpheroid(i, 5)
            xDatum(1, 2) = xSpheroid(i, 2)
            xDatum(1, 3) = xSpheroid(i, 3)
            xDatum(1, 4) = xSpheroid(i, 0)
            xDatum(1, 5) = xSpheroid(i, 1)
         End If
      End If
    End If
    
    Set tdbgEllipsoid.Array = xDatum
    
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
       
       
    
''-----------------------------------------------------------------------------------------
''YFC 20250310 - code dipindah execute saat pilih option drilling bath
''-----------------------------------------------------------------------------------------
''   set contractor cbo
'    bKeepOpenService = True
'   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
'      sSql = " SELECT   LU_MasterContractors.ContractorName, LU_ContractorTypes.ContractorType, LU_ContractorTypeLink.ContractorTypeLinkID "
'      sSql = sSql & " FROM     LU_MasterContractors,LU_ContractorTypes,LU_ContractorTypeLink "
'      sSql = sSql & " WHERE  LU_ContractorTypes.ContractorTypeID = LU_ContractorTypeLink.ContractorTypeID "
'      sSql = sSql & " AND    LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID "
'      sSql = sSql & " ORDER BY LU_ContractorTypes.ContractorType,LU_MasterContractors.ContractorName"
'   Else
'      sSql = " SELECT   LU_MasterContractors.ContractorName, " _
'           & "          LU_ContractorTypes.ContractorType, " _
'           & "          LU_ContractorTypeLink.ContractorTypeLinkID " _
'           & " FROM     LU_MasterContractors INNER JOIN (LU_ContractorTypes " _
'           & "          INNER JOIN LU_ContractorTypeLink ON " _
'           & "          LU_ContractorTypes.ContractorTypeID = " _
'           & "          LU_ContractorTypeLink.ContractorTypeID) ON " _
'           & "          LU_MasterContractors.ContractorID = " _
'           & "          LU_ContractorTypeLink.ContractorID " _
'           & " ORDER BY LU_ContractorTypes.ContractorType,LU_MasterContractors.ContractorName"
'   End If
'
''    Set rs = New ADODB.Recordset
''    rs.CursorLocation = adUseClient
''    RWEB_Open
''    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
''    Set rs.ActiveConnection = Nothing
''    RWEB_Close
'
'    'YFC 20240108 Update Methode GetDisconnectedRecordset
'    Set rs = New ADODB.Recordset
'    Set rs = GetDisconnectedRecordset(sSql)
'
'    Set xServ = New XArrayDB
'    xServ.ReDim 0, 0, 0, 2
'
'    Set dbService.Array = xServ
'
'    If rs.State <> adStateClosed Then
'        rs.MoveFirst
'        i = 0
'        Do While Not rs.EOF
'            xServ(i, 0) = rs.fields("ContractorTypeLinkID").value
'            xServ(i, 1) = rs.fields("ContractorName").value    'Previously 2
'            xServ(i, 2) = rs.fields("ContractorType").value    'Previously 1
'
'            rs.MoveNext
'            If Not rs.EOF Then
'                i = i + 1
'                xServ.AppendRows 1
'            End If
'        Loop
'    End If
'
'    dbService.ReBind
'
'    If rs.State <> adStateClosed Then
'        rs.Close
'    End If
'
''    'SetContractorCbo cboContractorName
''    If Not IsNull(rs_WDS.fields("ContractorTypeLinkId").value) Then
''        i = xServ.Find(0, 0, CStr(rs_WDS.fields("ContractorTypeLinkId").value))
''        If i >= 0 Then
''            txtService.Text = xServ(i, 1) '2)
''            dbService.Bookmark = i
''        End If
''    End If
''-----------------------------------------------------------------------------------------
    
    'If Not IsNull(rs_WDS.Fields("ContractorTypeLinkId")) And cboContractorName.ListCount > 0 Then
    '    For i = 0 To cboContractorName.ListCount - 1
    '        If cboContractorName.Column(4, i) = rs_WDS.Fields("ContractorTypeLinkId") _
    '        Then
    '            cboContractorName.ListIndex = i
    '            Exit For
    '        End If
    '    Next
    'End If


    cboHemi.Clear
    cboHemi.AddItem "N"
    cboHemi.AddItem "S"
    
    cboNHemi.Clear
    cboNHemi.AddItem "N"
    cboNHemi.AddItem "S"
    
    cboMeri.Clear
    cboMeri.AddItem "E"
    cboMeri.AddItem "W"
    
    cboHemiBottom.Clear
    cboHemiBottom.AddItem "N"
    cboHemiBottom.AddItem "S"
    
    cboMeriBottom.Clear
    cboMeriBottom.AddItem "E"
    cboMeriBottom.AddItem "W"
   
    
'   set datum elevation type combo:-
    sSql = "Select WEAuto,  ElevationType, Elevation_Code  from LU_Well_Elevations"
'    RWEB_Open
'    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
    
    'YFC 20240108 Update Methode GetDisconnectedRecordset
    Set rs = New ADODB.Recordset
    Set rs = GetDisconnectedRecordset(sSql)
    
    InitGridCombo dbElevationType
    
    'cboElevationType.Clear
    'If rs.RecordCount > 0 Then
    '  cboElevationType.Column() = rs.GetRows
    'End If
    
    dbElevationType.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        Do While Not rs.EOF
            cItem.Value = rs!WEAuto
            cItem.DisplayValue = rs!ElevationType
            dbElevationType.Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
    End If
    
    
    'If Not IsNull(rs_WDS.Fields("WEAuto")) And cboElevationType.ListCount > 0 Then
    '    For i = 0 To cboElevationType.ListCount - 1
    '        If cboElevationType.Column(0, i) = rs_WDS.Fields("WEAuto") _
    '        Then
    '            cboElevationType.ListIndex = i
    '            Exit For
    '        End If
    '    Next
    'End If
    
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set xElevation = New XArrayDB
    xElevation.ReDim 0, 0, 0, 0
    
    If Not IsNull(rs_WDS.Fields("WEAuto")) And dbElevationType.Columns(0).ValueItems.Count > 0 Then
        xElevation(0, 0) = rs_WDS.Fields("WEAuto")
    End If
        
    Set dbElevationType.Array = xElevation
    dbElevationType.ReBind
    
    
'   set country combo
    sSql = "Select Country_Id, Country from LU_Country Order by Country"
'    RWEB_Open
'    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
    
    'YFC 20240108 Update Methode GetDisconnectedRecordset
    Set rs = New ADODB.Recordset
    Set rs = GetDisconnectedRecordset(sSql)
    
    'cboCountry.Clear
    'If rs.RecordCount > 0 Then
    '  cboCountry.Column() = rs.GetRows
    'End If
    '
    'If Not IsNull(rs_WDS.Fields("Country_Id")) And cboCountry.ListCount > 0 _
    'Then
    '    For i = 0 To cboCountry.ListCount - 1
    '        If cboCountry.Column(0, i) = rs_WDS.Fields("Country_Id") _
    '        Then
    '            cboCountry.ListIndex = i
    '            Exit For
    '        End If
    '    Next
    'End If
    
    InitGridCombo dbCountry
    dflt_Country_Id = "au"
    dbCountry.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs.MoveFirst
    Do While Not rs.EOF
        cItem.Value = rs!Country_Id
        cItem.DisplayValue = rs!Country
        If UCase(rs!Country) = UCase(dflt_CountryName) Then dflt_Country_Id = rs!Country_Id
        dbCountry.Columns(0).ValueItems.Add cItem
        rs.MoveNext
    Loop
'
    If rs.State <> adStateClosed Then
        rs.Close
    End If
    
    Set xCountry = New XArrayDB
    xCountry.ReDim 0, 0, 0, 0
    '   set default country
    If IsNull(rs_WDS.Fields("Country_Id")) Then rs_WDS.Fields("Country_Id") = dflt_Country_Id
    If Not IsNull(rs_WDS.Fields("Country_Id")) And dbCountry.Columns(0).ValueItems.Count > 0 Then
        xCountry(0, 0) = rs_WDS.Fields("Country_Id")
    End If

    Set dbCountry.Array = xCountry
    dbCountry.ReBind
    If Len(Current.Well.Type) = 0 Then Current.Well.Type = "Main"
    txtWellType = Current.Well.Type
    txtWell(0) = rs_WDS!Well
    txtWell(1) = Nz(rs_WDS!Contract_Operator, "")
    txtWell(2) = Nz(rs_WDS!Field, "")
    txtWell(3) = Nz(rs_WDS!County, "")
    txtWell(4) = Nz(rs_WDS!Licence_Number, "")
    txtWell(5) = Nz(rs_WDS!State, "")
    txtWell(6) = Nz(rs_WDS!Province, "")
    txtWell(7) = Nz(rs_WDS!UWI, "")
    txtWell(8) = Nz(rs_WDS!API, "")
    txtWell(9) = Nz(rs_WDS!Location, "")
    txtWell(11) = Nz(rs_WDS!Permit, "")
    txtWell(12) = Nz(rs_WDS!Basin, "")  '//ARS-20110823
    txtCostCode = IIf(IsNull(rs_WDS.Fields("Cost_Code")), "", rs_WDS.Fields("Cost_Code"))
    mskAFE_Amount.Text = Format(IIf(IsNull(rs_WDS.Fields("AFE_Amount")), "0", rs_WDS.Fields("AFE_Amount")), "Currency")
    txtAFE_Amount.Text = Format(CCur(mskAFE_Amount.Text), "Currency")
    
    '//YFC20240103
    If IsNull(rs_WDS!IsBatchDrilling) Or rs_WDS!IsBatchDrilling = False Then
      optBatchType(0).Value = False
      optBatchType(1).Value = True
    Else
      optBatchType(0).Value = True
      optBatchType(1).Value = False
    End If
    
    txtGeo(0) = IIf(IsNull(rs_WDS.Fields("Lat_Deg")), "", Abs(rs_WDS.Fields("Lat_Deg")))
    If Not IsNull(rs_WDS.Fields("Lat_Deg")) Then
      If rs_WDS.Fields("Lat_Deg") < 0 Then
        cboHemi.ListIndex = 1
      Else
        cboHemi.ListIndex = 0
      End If
    End If
    
    txtGeo(1) = IIf(IsNull(rs_WDS.Fields("Long_Deg")), "", Abs(rs_WDS.Fields("Long_Deg")))
    If Not IsNull(rs_WDS.Fields("Long_Deg")) Then
      If rs_WDS.Fields("Long_Deg") < 0 Then
        cboMeri.ListIndex = 1
      Else
        cboMeri.ListIndex = 0
      End If
    End If
    
    txtGeo(3) = IIf(IsNull(rs_WDS.Fields("Northing")), "", _
      Format(Abs(rs_WDS.Fields("Northing")), "#.000"))
    If Not IsNull(rs_WDS.Fields("Northing")) Then
      If rs_WDS.Fields("Northing") < 0 Then
        cboNHemi.ListIndex = 1
      Else
        cboNHemi.ListIndex = 0
      End If
    End If
    
'   set Off-shore or on-shore options
    If IsNull(rs_WDS.Fields("Offshore")) Then rs_WDS.Fields("Offshore").Value = 1
    If rs_WDS.Fields("Offshore").Value Then
      optOffShore(1).Value = True
    Else
      optOffShore(0).Value = True
    End If
  ' MsgBox "Off-Shore = " & optOffShore(1).Value & "; On-shore = " & optOffShore(0).Value
    optOffShore(0).Enabled = bWriteOK
    optOffShore(1).Enabled = bWriteOK
  
    
    txtGeo(15) = IIf(IsNull(rs_WDS.Fields("Lat_Min")), "", rs_WDS.Fields("Lat_Min"))
    txtGeo(17) = IIf(IsNull(rs_WDS.Fields("Lat_Sec")), "", _
      Format(rs_WDS.Fields("Lat_Sec"), "#.00000"))
    
    txtGeo(14) = IIf(IsNull(rs_WDS.Fields("Long_Min")), "", rs_WDS.Fields("Long_Min"))
    txtGeo(16) = IIf(IsNull(rs_WDS.Fields("Long_Sec")), "", _
      Format(rs_WDS.Fields("Long_Sec"), "#.00000"))
    
    txtGeo(2) = IIf(IsNull(rs_WDS.Fields("Easting")), "", _
      Format(rs_WDS.Fields("Easting"), "#.000"))
 
      
 '  txtGeo(4) = IIf(IsNull(rs_WDS.Fields("WEAuto")), "", rs_WDS.Fields("WEAuto"))
 '  txtGeo(5) = IIf(IsNull(rs_WDS.Fields("UTM_Zone")), "", rs_WDS.Fields("UTM_Zone"))
    txtGeo(6) = IIf(IsNull(rs_WDS.Fields("Seismic_Reference")), "", rs_WDS.Fields("Seismic_Reference"))
    
    Dim strCaption As String
    strCaption = ""
    
    X = cu.getX("Well_Table", "Permanent_Datum", rs_WDS.Fields("Permanent_Datum"))
    strCaption = "Datum Elevation"
    lblPermanent_Datum.Caption = strCaption & " (" & cu.Label & ")"
    txtGeo(7) = IIf(IsNull(X), "", Format(X, "#.00"))
    txtGeo(7).Tag = txtGeo(7).Text
    
    
'    '-----------------------------------------------------------------------------------------
'    'YFC 20250310 - code dipindah execute saat pilih option drilling bath
'    '-----------------------------------------------------------------------------------------
'    Call getRBRTDatum
'    strCaption = "Rig KB above Datum"
'    lblRig_KB_above_Datum.Caption = strCaption & " (" & cu.Label & ")"
'
'    strCaption = "Rig RT above Datum "
'    lblRig_RT_above_Datum.Caption = strCaption & " (" & cu.Label & ")"
'
'    If rs_RBRTDatum.RecordCount > 0 Then
'       X = cu.getX("Well_Table", "Rig_KB_above_Datum", rs_RBRTDatum.fields("Rig_KB_above_Datum"))
'       txtGeo(8) = IIf(IsNull(X), "", Format(X, "#.00"))
'       txtGeo(8).Tag = txtGeo(8).Text
'
'       X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs_RBRTDatum.fields("Rig_RT_above_Datum"))
'       txtGeo(9) = IIf(IsNull(X), "", Format(X, "#.00"))
'       txtGeo(9).Tag = txtGeo(9).Text
'
'       txtGeo(13) = IIf(IsNull(rs_RBRTDatum.fields("Rig_Name")), "", rs_RBRTDatum.fields("Rig_Name"))
'
'       'SetContractorCbo cboContractorName
'       If Not IsNull(rs_RBRTDatum.fields("ContractorTypeLinkId").value) Then
'          i = xServ.Find(0, 0, CStr(rs_RBRTDatum.fields("ContractorTypeLinkId").value))
'          If i >= 0 Then
'              txtService.Text = xServ(i, 1) '2)
'              dbService.Bookmark = i
'          End If
'       End If
'    Else
'       txtGeo(8).Text = ""
'       txtGeo(9).Text = ""
'       txtGeo(13) = ""
'       txtService.Text = ""
'    End If
'    '-----------------------------------------------------------------------------------------
    
'    X = cu.getX("Well_Table", "Permanent_Datum", rs_WDS.fields("Permanent_Datum"))
'    lblPermanent_Datum.Caption = lblPermanent_Datum.Caption & " (" & cu.Label & ")"
'    txtGeo(7) = IIf(IsNull(X), "", Format(X, "#.00"))
'    txtGeo(7).Tag = txtGeo(7).Text
'
'    X = cu.getX("Well_Table", "Rig_KB_above_Datum", rs_WDS.fields("Rig_KB_above_Datum"))
'    lblRig_KB_above_Datum.Caption = lblRig_KB_above_Datum.Caption & " (" & cu.Label & ")"
'    txtGeo(8) = IIf(IsNull(X), "", Format(X, "#.00"))
'    txtGeo(8).Tag = txtGeo(8).Text
'
'    X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs_WDS.fields("Rig_RT_above_Datum"))
'    lblRig_RT_above_Datum.Caption = lblRig_RT_above_Datum.Caption & " (" & cu.Label & ")"
'    txtGeo(9) = IIf(IsNull(X), "", Format(X, "#.00"))
'    txtGeo(9).Tag = txtGeo(9).Text
    
    strCaption = "GL Elevation"
    X = cu.getX("Well_Table", "GL_Elevation", rs_WDS.Fields("GL_Elevation"))
    lblGL_Elevation.Caption = strCaption & " (" & cu.Label & ")"
    'lblGL_Elevation.Caption = lblGL_Elevation.Caption & " (" & cu.Label & ")"
    txtGeo(10) = IIf(IsNull(X), "", Format(X, "#.00"))
    txtGeo(10).Tag = txtGeo(10).Text
    
    strCaption = "Water Depth"
    X = cu.getX("Well_Table", "Water_Depth", rs_WDS.Fields("Water_Depth"))
    lblWater_Depth.Caption = strCaption & " (" & cu.Label & ")"
'    lblWater_Depth.Caption = lblWater_Depth.Caption & " (" & cu.Label & ")"
    txtGeo(11) = IIf(IsNull(X), "", Format(X, "#.00"))
    txtGeo(11).Tag = txtGeo(11).Text
    
    txtGeo(12) = IIf(IsNull(rs_WDS.Fields("UTM_Zone")), "", rs_WDS.Fields("UTM_Zone"))
    
'    'YFC diubah
'    txtGeo(13) = IIf(IsNull(rs_WDS.fields("Rig_Name")), "", rs_WDS.fields("Rig_Name"))
    
    
    
'   txtObj(0) = IIf(IsNull(rs_WDS.Fields("Designation")), "", rs_WDS.Fields("Designation"))
    
    'If lSidetrack = 0 Then
        txtObj(1) = IIf(IsNull(rs_WDS.Fields("Primary_Objective")), "", rs_WDS.Fields("Primary_Objective"))
        txtObj(2) = IIf(IsNull(rs_WDS.Fields("Secondary_Objective")), "", rs_WDS.Fields("Secondary_Objective"))
        txtObj(3) = IIf(IsNull(rs_WDS.Fields("Play_Type")), "", rs_WDS.Fields("Play_Type"))
    
        X = cu.getX("Well_Table", "Planned_TD", rs_WDS.Fields("Planned_TD"))
        lblPlanned_TD.Caption = Mid(lblPlanned_TD.Caption, 1, InStr(lblPlanned_TD.Caption, _
          "(x")) & cu.Label & " " & Mid(lblPlanned_TD.Caption, InStr(lblPlanned_TD.Caption, _
          "(x") + 3)
         
        txtObj(4) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(4).Tag = txtObj(4).Text
        
        X = cu.getX("Well_Table", "Planned_TVDSS", rs_WDS.Fields("Planned_TVDSS"))
        'lblPlanned_TVDSS.Caption = Mid(lblPlanned_TVDSS.Caption, 1, InStr(lblPlanned_TVDSS.Caption, _
          "(x")) & cu.Label & " " & Mid(lblPlanned_TVDSS.Caption, InStr(lblPlanned_TVDSS.Caption, _
          "(x") + 3)
        lblPlanned_TVDSS.Caption = Mid(lblPlanned_TVDSS.Caption, 1, InStr(lblPlanned_TVDSS.Caption, _
          "(x")) & cu.Label("Well_Table", "Planned_TVDSS") & " TVD" & Current.Well.ElevationCode & ")"
        txtObj(5) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(5).Tag = txtObj(5).Text
    
        X = cu.getX("Well_Table", "Post_Drill_TD", rs_WDS.Fields("Post_Drill_TD"))
        lblPost_Drill_TD.Caption = Mid(lblPost_Drill_TD.Caption, 1, InStr(lblPost_Drill_TD.Caption, _
          "(x")) & cu.Label & " " & Mid(lblPost_Drill_TD.Caption, InStr(lblPost_Drill_TD.Caption, _
          "(x") + 3)
        txtObj(7) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(7).Tag = txtObj(7).Text
        
        
        X = cu.getX("Well_Table", "Post_Drill_TVDSS", rs_WDS.Fields("Post_Drill_TVDSS"))
        'lblPost_Drill_TVDSS.Caption = Mid(lblPost_Drill_TVDSS.Caption, 1, InStr(lblPost_Drill_TVDSS.Caption, _
          "(x")) & cu.Label & " " & Mid(lblPost_Drill_TVDSS.Caption, InStr(lblPost_Drill_TVDSS.Caption, _
          "(x") + 3)
        lblPost_Drill_TVDSS.Caption = Mid(lblPost_Drill_TVDSS.Caption, 1, InStr(lblPost_Drill_TVDSS.Caption, _
          "(x")) & cu.Label("Well_Table", "Post_Drill_TVDSS") & "  TVD" & Current.Well.ElevationCode & ")"
        txtObj(8) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(8).Tag = txtObj(8).Text
        
        
        'ARS-20120828
        X = cu.getX("Well_Table", "Logger_TD", rs_WDS.Fields("Logger_TD"))
        lblLogger_TD.Caption = Mid(lblLogger_TD.Caption, 1, InStr(lblLogger_TD.Caption, _
          "(x")) & cu.Label & " " & Mid(lblLogger_TD.Caption, InStr(lblLogger_TD.Caption, _
          "(x") + 3)
        txtObj(9) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(9).Tag = txtObj(9).Text
        
        
        X = cu.getX("Well_Table", "Logger_TVDSS", rs_WDS.Fields("Logger_TVDSS"))
        lblLogger_TVDSS.Caption = Mid(lblLogger_TVDSS.Caption, 1, InStr(lblLogger_TVDSS.Caption, _
          "(x")) & cu.Label("Well_Table", "Logger_TVDSS") & "  TVD" & Current.Well.ElevationCode & ")"
        txtObj(10) = IIf(IsNull(X), "", Format(X, "#.00"))
        txtObj(10).Tag = txtObj(10).Text
        'end of ARS-20120828
        
    'End If
            
    X = cu.getX("Well_Table", "Plugback_TD_MD", rs_WDS.Fields("Plugback_TD_MD"))
    lblPlugback_TD_MD.Caption = Mid(lblPlugback_TD_MD.Caption, 1, InStr(lblPlugback_TD_MD.Caption, _
      "(x")) & cu.Label & " " & Mid(lblPlugback_TD_MD.Caption, InStr(lblPlugback_TD_MD.Caption, _
      "(x") + 3)
    txtObj(6) = IIf(IsNull(X), "", Format(X, "#.00"))
    txtObj(6).Tag = txtObj(6).Text
    
    
    
    rtfGeoSummary = "" & rs_WDS.Fields("Geological_Summary")
    rtfDrilling = "" & rs_WDS.Fields("Drilling_Summary")
    
    ''-----------------------------------------------
    ''YFC di remark diset saat objBatchType di Click
    ''-----------------------------------------------
    SetDateTimes 0, 6
    ''-----------------------------------------------
    
    tabwell.Tab = 0
 
    
   'Calculate Cost Fields on well Tab
    
    If Trim(rs_WDS.Fields("Well").Value) = "NEW WELL" Then
        txtCostCode.Text = ""
        txtTotalWellCost.Text = Format(0, "Currency")
        txtAvgDailyCost.Text = Format(0, "Currency")
        lblCostPct.Caption = "0.0%"
        txtTotalDaysOnLocation.Text = ""
        txtDaysOnContract.Text = ""
        txtDaysFromSpud.Text = ""
    Else
      Call CalculateTotalWellCost
      
      
      If optBatchType(1) = True Then
'         ' Days on Location
'           If (IsNull(dtpDate(3).value) = False) And (IsNull(dtpDate(0).value) = False) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(3).value) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(3)) = True) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf IsNull(dtpDate(0).value) Then
'             frmWellEdit.txtTotalDaysOnLocation.Text = ""
'           End If

         ' Days on Contract
           If (IsNull(dtpDate(5).Value) = False) And (IsNull(dtpDate(4).Value) = False) Then
               'sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).Value, dtpDate(5).Value) / 24), "##,##0.00")
               frmWellEdit.txtDaysOnContract.Text = CalculateDateDiff(dtpDate(4).Value, dtpDate(5).Value) '  sDateDiff
           ElseIf IsNull(dtpDate(4).Value) = False Then
               'sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).Value, Now()) / 24), "##,##0.00")
               frmWellEdit.txtDaysOnContract.Text = CalculateDateDiff(dtpDate(4).Value, Now()) ' sDateDiff
           ElseIf IsNull(dtpDate(4).Value) Then
             frmWellEdit.txtDaysOnContract.Text = ""
           End If

         ' Days from spud
           If IsNull(dtpDate(1).Value) = False And IsNull(dtpDate(3).Value) = False Then
               'sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).Value, dtpDate(3).Value) / 24), "##,##0.00")
               frmWellEdit.txtDaysFromSpud.Text = CalculateDateDiff(dtpDate(1).Value, dtpDate(3).Value) ' sDateDiff
           ElseIf IsNull(dtpDate(1).Value) = False Then
               'sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).Value, Now()) / 24), "##,##0.00")
               frmWellEdit.txtDaysFromSpud.Text = CalculateDateDiff(dtpDate(1).Value, Now()) ' sDateDiff
           ElseIf IsNull(dtpDate(1).Value) Then
               frmWellEdit.txtDaysFromSpud.Text = ""
           End If

           If rs.State <> adStateClosed Then
               rs.Close
           End If
      Else
         Dim rsDrillingPhase As ADODB.Recordset
         Dim rsDrillingRig As ADODB.Recordset
         
         Dim intI As Integer
         Dim sStart As String
         Dim sEnd As String
         Dim decTotalDays As Variant
         Dim decTotalContract As Variant
         Dim decMinute As Variant
         Dim decHour As Variant
         Dim decDay As Variant
         
         
         
         Label59.Caption = "Total Days on Well"
         
           ' Days on Contract
           sSql = "Select Date_Time_On_Contract, Date_Time_Off_Contract from Drilling_Rig  " _
                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " " _
                  & " Order By Rig_RT_Above_Datum Asc "


           'YFC 20240108 Update Methode GetDisconnectedRecordset
           Set rsDrillingRig = New ADODB.Recordset
           Set rsDrillingRig = GetDisconnectedRecordset(sSql)

            
            
           If rsDrillingRig.RecordCount > 0 Then
               decTotalContract = 0
               rsDrillingRig.MoveFirst
               Do While Not rsDrillingRig.EOF
                  If Not IsNull(rsDrillingRig.Fields("Date_Time_On_Contract")) Then
                     sStart = Format(CDate(rsDrillingRig.Fields("Date_Time_On_Contract")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRig.Fields("Date_Time_On_Contract")

                     If IsNull(rsDrillingRig.Fields("Date_Time_Off_Contract")) Then
                        sEnd = Format(CDate(rsDrillingRig.Fields("Date_Time_On_Contract")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRig.Fields("Date_Time_On_Contract")
                     Else
                        sEnd = Format(CDate(rsDrillingRig.Fields("Date_Time_Off_Contract")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRig.Fields("Date_Time_Off_Contract")
                     End If

                     decTotalContract = decTotalContract + CCur(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24)
                  End If

                  rsDrillingRig.MoveNext
               Loop
           End If

            
           sDateDiff = Format(decTotalContract, "##,##0.00")
           frmWellEdit.txtDaysOnContract.Text = sDateDiff


           sStart = ""
           Dim sAcuan As String
           Dim rsReport As New ADODB.Recordset
           Dim sReport As String
           sSql = "select top 1 report_date From Morning_Report_Table Where HoleID = " & SqlGUID(Current.Well.HoleID) & " Order By Report_Date Desc"

           'YFC 20240108 Update Methode GetDisconnectedRecordset
           Set rsReport = New ADODB.Recordset
           Set rsReport = GetDisconnectedRecordset(sSql)

           If rsReport.RecordCount > 0 Then
               If Not IsNull(rsReport.Fields("report_date")) Then
                  If Not b6AM Then
                     sReport = Format(rsReport.Fields("report_date") + (TimeValue("23:59:59")), "yyyy-MM-dd hh:mm:ss")
                  Else
                     sReport = Format(rsReport.Fields("report_date") + (TimeValue("05:59:59")), "yyyy-MM-dd hh:mm:ss")
                  End If
               Else
                  sReport = "1800/01/01"
               End If
           Else
               sReport = "1800/01/01"
           End If
           
           'MsgBox ("Date Report: " & sReport)

           Dim rsRigReleased As New ADODB.Recordset
           Dim sRigReleased As String
           sSql = "Select Top 1 Date_Time_Rig_Released From Drilling_Rig Where HoleId = " & SqlGUID(Current.Well.HoleID) & " Order By Date_Time_Rig_Released Desc  "

           'YFC 20240108 Update Methode GetDisconnectedRecordset
           Set rsRigReleased = New ADODB.Recordset
           Set rsRigReleased = GetDisconnectedRecordset(sSql)

           If rsRigReleased.RecordCount > 0 Then
               If Not IsNull(rsRigReleased.Fields("Date_Time_Rig_Released")) Then
                  sRigReleased = Format(rsRigReleased.Fields("Date_Time_Rig_Released"), "yyyy-MM-dd hh:mm:ss")
                  'MsgBox ("Awal Rig Releases: " & sRigReleased)
                  If CDate(sReport) <> CDate("01/01/1800") Then
                      If CDate(sRigReleased) > CDate(sReport) Then
                          sAcuan = sRigReleased
                      Else
                          sAcuan = sReport
                      End If
                  Else
                      sAcuan = sRigReleased
                  End If
               Else
                  sRigReleased = "1800/01/01"
                  If CDate(sReport) <> CDate("01/01/1800") Then
                      sAcuan = sReport
                  Else
                      sAcuan = "01/01/1800"
                  End If
               End If
           Else
               sRigReleased = "1800/01/01"
               If CDate(sReport) <> CDate("01/01/1800") Then
                   sAcuan = sReport
               Else
                   sAcuan = "01/01/1800"
               End If
           End If

            'MsgBox (sAcuan)
'           sAcuan = sReport
'           If CDate(sRigReleased) > CDate(sReport) Then
'               sAcuan = sRigReleased
'           End If

           'MsgBox ("Date Acuan Awal: " & sAcuan)

           Dim sSpud As String
           Dim sSpudBefore As String
           Dim decTotalSpud As Variant
           sSql = "Select  Start_Section_Date From drilling_phase " _
                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud = 1" _
                  & " Order By Start_Section_Date Asc  "

           'YFC 20240108 Update Methode GetDisconnectedRecordset
           Set rsDrillingRig = New ADODB.Recordset
           Set rsDrillingRig = GetDisconnectedRecordset(sSql)

           Dim rsDrillingRigBySpud As New ADODB.Recordset
           Dim dblMinute As Double
           Dim dblHours As Double

           If rsDrillingRig.RecordCount > 0 Then
               sSpud = Format(CDate(rsDrillingRig.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
               sSpudBefore = Format(CDate(rsDrillingRig.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")

               'MsgBox ("Posisi Awal Spud Date: " & sSpud)

               If CDate(sAcuan) < CDate(sSpud) Then
               Else
                  sSql = "Select  *  FROM Drilling_Phase " _
                     & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud is null and istdreached is null And Start_Section_Date > '" & Format(CDate(sSpud), "yyyy-MM-dd") & "'" _
                     & " Order By Start_Section_Date Asc  "

                  'YFC 20240108 Update Methode GetDisconnectedRecordset
                  Set rsDrillingRigBySpud = New ADODB.Recordset
                  Set rsDrillingRigBySpud = GetDisconnectedRecordset(sSql)

                  If rsDrillingRigBySpud.RecordCount > 0 Then
                     
                     i = 0
                     rsDrillingRigBySpud.MoveFirst
                     Do While Not rsDrillingRigBySpud.EOF
                        If IsNull(rsDrillingRigBySpud.Fields("End_Section_Date")) Then
                           sEnd = Format(CDate(rsDrillingRigBySpud.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("Start_Section_Date")
                        Else
                           sEnd = Format(CDate(rsDrillingRigBySpud.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("End_Section_Date")
                        End If
                           
                        If CDate(sAcuan) < CDate(sEnd) Then
                           If CDate(sAcuan) > CDate(sSpud) Then
                               sSpudBefore = sSpud
                           End If
                           
                           decTotalSpud = decTotalSpud + getDays(sSpudBefore, sAcuan)
                           'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpudBefore), CDate(sAcuan)) / 24)
                           Exit Do
                        Else
                           
                          If Not IsNull(rsDrillingRigBySpud.Fields("End_Section_Date")) Then
                              sEnd = Format(CDate(rsDrillingRigBySpud.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("End_Section_Date")
                              decTotalSpud = decTotalSpud + getDays(sSpud, sEnd)
                              'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)
                           Else
'                             decTotalSpud = decTotalSpud + getDays(sSpud, sAcuan)
                              
                              'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sAcuan)) / 24)
'                              If i = rsDrillingRigBySpud.RecordCount - 1 Then
'                                 decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sAcuan)) / 24)
'                              Else
'                                 decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)
'                              End If
                              'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sAcuan)) / 24)
                              'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)
                           End If
                           'decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)

                           If IsNull(rsDrillingRigBySpud.Fields("End_Section_Date")) Then
                              sSpudBefore = Format(CDate(rsDrillingRigBySpud.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("Start_Section_Date")
                           Else
                              sSpudBefore = Format(CDate(rsDrillingRigBySpud.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("End_Section_Date")
                           End If
                        End If

                        

                        rsDrillingRigBySpud.MoveNext
                        
                        If i < rsDrillingRigBySpud.RecordCount - 1 Then
                            sSpud = Format(CDate(rsDrillingRigBySpud.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss") 'rsDrillingRigBySpud.Fields("Start_Section_Date")
                        End If
                        
                        'MsgBox ("ganti tanggal spud date: " & sSpud)
                        
                        i = i + 1
                     Loop
                  End If
               End If
           End If


           sDateDiff = Format(decTotalSpud, "##,##0.00")
           frmWellEdit.txtDaysFromSpud.Text = sDateDiff
      End If
      
      
      
'      '   Calculate Total Cost from Morning reports Table
'         If optBatchType(1) = True Then
'              Label59.Caption = "Days On Location"
'
'              sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'                  & "AS CountOfCost " _
'                  & " FROM Morning_Report_Table, tblSidetrack " _
'                  & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
'                  & " AND tblSidetrack.WellID = " & SqlGUID(Current.Well.ID)
'
''              RWEB_Open
''              Set rs = New ADODB.Recordset
''              rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''              Set rs.ActiveConnection = Nothing
''              RWEB_Close
'
'              'YFC 20240108 Update Methode GetDisconnectedRecordset
'              Set rs = New ADODB.Recordset
'              Set rs = GetDisconnectedRecordset(sSql)
'
'              If (rs!CountOfCost) = 0 Then
'                txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'                txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'                lblCostPct.Caption = "0.0%"
'              Else
'                'txtTotalWellCost.Text = "" & "$" & CCur(rs![Total Cost])
'                'txtAvgDailyCost.Text = "$" & CCur(rs![Average Cost])
'                txtTotalWellCost.Text = Format(rs.fields("TotalCost").value, "Currency")
'                txtAvgDailyCost.Text = Format(rs.fields("AverageCost").value, "Currency")
'                If CCur(mskAFE_Amount.Text) > 0 Then
'                  lblCostPct.Caption = Format(rs.fields("TotalCost").value / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'                Else
'                  lblCostPct.Caption = "0.0%"
'                End If
'              End If
'
'
'
'            ' Days on Location
'              If (IsNull(dtpDate(6).value) = False) And (IsNull(dtpDate(0).value) = False) Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(6).value) / 24), "##,##0.00")
'                  frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'              ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(6)) = True) Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
'                  frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'              ElseIf IsNull(dtpDate(0).value) Then
'                frmWellEdit.txtTotalDaysOnLocation.Text = ""
'              End If
'
'            ' Days on Contract
'              If (IsNull(dtpDate(5).value) = False) And (IsNull(dtpDate(4).value) = False) Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, dtpDate(5).value) / 24), "##,##0.00")
'                  frmWellEdit.txtDaysOnContract.Text = sDateDiff
'              ElseIf IsNull(dtpDate(4).value) = False Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, Now()) / 24), "##,##0.00")
'                  frmWellEdit.txtDaysOnContract.Text = sDateDiff
'              ElseIf IsNull(dtpDate(4).value) Then
'                frmWellEdit.txtDaysOnContract.Text = ""
'              End If
'
'            ' Days from spud
'              If IsNull(dtpDate(1).value) = False And IsNull(dtpDate(3).value) = False Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, dtpDate(3).value) / 24), "##,##0.00")
'                  frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'              ElseIf IsNull(dtpDate(1).value) = False Then
'                  sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, Now()) / 24), "##,##0.00")
'                  frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'              ElseIf IsNull(dtpDate(1).value) Then
'                  frmWellEdit.txtDaysFromSpud.Text = ""
'              End If
'
'              If rs.State <> adStateClosed Then
'                  rs.Close
'              End If
'         Else
'            Dim rsDrillingPhase As ADODB.Recordset
'            Dim rsDrillingRig As ADODB.Recordset
'            Dim rsMorning As ADODB.Recordset
'
'            Dim intI As Integer
'            Dim sStart As String
'            Dim sEnd As String
'            Dim decTotalCost As Variant
'            Dim decTotalDays As Variant
'            Dim decAverage As Variant
'            Dim decTotalContract As Variant
'
'            Label59.Caption = "Total Days on Well"
'
'
'
'            sSql = "Select  Start_Section_Date, End_Section_Date From Drilling_Phase " _
'                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud is null And IsTdReached is null" _
'                  & " Order By Start_Section_Date Asc  "
'
'
''            RWEB_Open
''            Set rsDrillingPhase = New ADODB.Recordset
''            rsDrillingPhase.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''            Set rsDrillingPhase.ActiveConnection = Nothing
''            RWEB_Close
'
'            'YFC 20240108 Update Methode GetDisconnectedRecordset
'            Set rsDrillingPhase = New ADODB.Recordset
'            Set rsDrillingPhase = GetDisconnectedRecordset(sSql)
'
'
'
'            decTotalCost = 0
'            decTotalDays = 0
'            If rsDrillingPhase.RecordCount > 0 Then
'               rsDrillingPhase.MoveFirst
'               Do While Not rsDrillingPhase.EOF
'                  sStart = Format(CDate(rsDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd")
'                  If IsNull(rsDrillingPhase.fields("End_Section_Date")) Then
'                     sEnd = Format(CDate(rsDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd")
'                  Else
'                     sEnd = Format(CDate(rsDrillingPhase.fields("End_Section_Date")), "yyyy-MM-dd")
'                  End If
'
'
'                  sSql = "Select SUM(Daily_Cost) as Daily_Cost  From Morning_Report_Table Where Report_Date between '" & sStart & "' and '" & sEnd & "'"
'
''                  RWEB_Open
''                  Set rsMorning = New ADODB.Recordset
''                  rsMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''                  Set rsMorning.ActiveConnection = Nothing
''                  RWEB_Close
'
'                  'YFC 20240108 Update Methode GetDisconnectedRecordset
'                  Set rsMorning = New ADODB.Recordset
'                  Set rsMorning = GetDisconnectedRecordset(sSql)
'
'                  If rsMorning.RecordCount > 0 Then
''                     If Not IsNull(rsMorning.fields("Daily_Cost")) Then
''                        decTotalCost = decTotalCost + CDbl(rsMorning.fields("Daily_Cost"))
''                     End If
'                     decTotalCost = decTotalCost + SafeCurrency(rsMorning.fields("Daily_Cost"))
'
'                     decTotalDays = decTotalDays + CCur(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24)
'                  End If
'
'                  rsDrillingPhase.MoveNext
'               Loop
'
'
'               decTotalCost = decTotalCost + SafeCurrency(rs_WDS.fields("PreDrilling_Cost"))
'               decTotalCost = decTotalCost + SafeCurrency(rs_WDS.fields("PostDrilling_Cost"))
'
'
''               If Not IsNull(rs_WDS.fields("PreDrilling_Cost")) Then
''                  decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PreDrilling_Cost"))
''               End If
''
''               If Not IsNull(rs_WDS.fields("PostDrilling_Cost")) Then
''                  decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PostDrilling_Cost"))
''               End If
'
'               decAverage = decTotalCost / decTotalDays
'
'               txtTotalWellCost.Text = Format(decTotalCost, "Currency")
'               txtAvgDailyCost.Text = Format(decAverage, "Currency")
'               If CCur(mskAFE_Amount.Text) > 0 Then
'                 lblCostPct.Caption = Format(decTotalCost / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'               Else
'                 lblCostPct.Caption = "0.0%"
'               End If
'            Else
'               txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'               txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'               lblCostPct.Caption = "0.0%"
'            End If
'
'            ' Days on Location
'           frmWellEdit.txtTotalDaysOnLocation.Text = CStr(decTotalDays)
'
'
'
'           ' Days on Contract
'           sSql = "Select Date_Time_On_Contract, Date_Time_Off_Contract from Drilling_Rig  " _
'                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " " _
'                  & " Order By Rig_RT_Above_Datum Asc "
'
''           RWEB_Open
''           Set rsDrillingRig = New ADODB.Recordset
''           rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''           Set rsDrillingRig.ActiveConnection = Nothing
''           RWEB_Close
'
'           'YFC 20240108 Update Methode GetDisconnectedRecordset
'           Set rsDrillingRig = New ADODB.Recordset
'           Set rsDrillingRig = GetDisconnectedRecordset(sSql)
'
'
'           If rsDrillingRig.RecordCount > 0 Then
'               decTotalContract = 0
'               rsDrillingRig.MoveFirst
'               Do While Not rsDrillingRig.EOF
'                  If Not IsNull(rsDrillingRig.fields("Date_Time_On_Contract")) Then
'                     sStart = rsDrillingRig.fields("Date_Time_On_Contract")
'
'                     If IsNull(rsDrillingRig.fields("Date_Time_Off_Contract")) Then
'                        sEnd = DateTime.Now
'                     Else
'                        sEnd = rsDrillingRig.fields("Date_Time_Off_Contract")
'                     End If
'
'                     decTotalContract = decTotalContract + CCur(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24)
'                  End If
'
'                  rsDrillingRig.MoveNext
'               Loop
'           End If
'
'
'           sDateDiff = Format(decTotalContract, "##,##0.00")
'           frmWellEdit.txtDaysOnContract.Text = sDateDiff
'
'           Dim sAcuan As String
'           Dim rsReport As New ADODB.Recordset
'           Dim sReport As String
'           sSql = "select top 1 report_date From Morning_Report_Table Where HoleID = " & SqlGUID(Current.Well.HoleID) & " Order By Report_Date Desc"
''           RWEB_Open
''           rsReport.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''           Set rsReport.ActiveConnection = Nothing
''           RWEB_Close
'
'           'YFC 20240108 Update Methode GetDisconnectedRecordset
'           Set rsReport = New ADODB.Recordset
'           Set rsReport = GetDisconnectedRecordset(sSql)
'
'           If rsReport.RecordCount > 0 Then
'               If Not IsNull(rsReport.fields("report_date")) Then
'                  If Not b6AM Then
'                     sReport = Format(rsReport.fields("report_date") + (TimeValue("23:59:59")), "yyyy-MM-dd hh:mm:ss")
'                  Else
'                     sReport = Format(rsReport.fields("report_date") + (TimeValue("05:59:59")), "yyyy-MM-dd hh:mm:ss")
'                  End If
'               Else
'                  sReport = "1800/01/01"
'               End If
'
'
'           Else
'               sReport = "1800/01/01"
'           End If
'
'
'
'           Dim rsRigReleased As New ADODB.Recordset
'           Dim sRigReleased As String
'           sSql = "Select Top 1 Date_Time_Rig_Released From Drilling_Rig Where HoleId = " & SqlGUID(Current.Well.HoleID) & " Order By Date_Time_Rig_Released Desc  "
''           RWEB_Open
''           rsRigReleased.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''           Set rsRigReleased.ActiveConnection = Nothing
''           RWEB_Close
'
'           'YFC 20240108 Update Methode GetDisconnectedRecordset
'           Set rsRigReleased = New ADODB.Recordset
'           Set rsRigReleased = GetDisconnectedRecordset(sSql)
'
'           If rsRigReleased.RecordCount > 0 Then
'               If Not IsNull(rsRigReleased.fields("Date_Time_Rig_Released")) Then
'                  sRigReleased = Format(rsRigReleased.fields("Date_Time_Rig_Released"), "yyyy-MM-dd hh:mm:ss")
'               Else
'                  sRigReleased = "1800/01/01"
'               End If
'           Else
'               sRigReleased = "1800/01/01"
'           End If
'
'
'           sAcuan = sReport
'           If CDate(sRigReleased) > CDate(sReport) Then
'               sAcuan = sRigReleased
'           End If
'
'
'           Dim sSpud As String
'           Dim sSpudBefore As String
'           Dim decTotalSpud As Variant
'           sSql = "Select  Start_Section_Date From drilling_phase " _
'                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud = 1" _
'                  & " Order By Start_Section_Date Asc  "
'
''           RWEB_Open
''           Set rsDrillingRig = New ADODB.Recordset
''           rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''           Set rsDrillingRig.ActiveConnection = Nothing
''           RWEB_Close
'
'           'YFC 20240108 Update Methode GetDisconnectedRecordset
'           Set rsDrillingRig = New ADODB.Recordset
'           Set rsDrillingRig = GetDisconnectedRecordset(sSql)
'
'           Dim rsDrillingRigBySpud As New ADODB.Recordset
'
'           If rsDrillingRig.RecordCount > 0 Then
'               sSpud = Format(CDate(rsDrillingRig.fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'               sSpudBefore = Format(CDate(rsDrillingRig.fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'
'               If CDate(sAcuan) < CDate(sSpud) Then
'               Else
'                  sSql = "Select  *  FROM Drilling_Phase " _
'                     & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud is null And Start_Section_Date > '" & sSpud & "'" _
'                     & " Order By Start_Section_Date Asc  "
'
''                  RWEB_Open
''                  rsDrillingRigBySpud.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''                  Set rsDrillingRigBySpud.ActiveConnection = Nothing
''                  RWEB_Close
'
'                  'YFC 20240108 Update Methode GetDisconnectedRecordset
'                  Set rsDrillingRigBySpud = New ADODB.Recordset
'                  Set rsDrillingRigBySpud = GetDisconnectedRecordset(sSql)
'
'                  If rsDrillingRigBySpud.RecordCount > 0 Then
'                     rsDrillingRigBySpud.MoveFirst
'                     Do While Not rsDrillingRigBySpud.EOF
'                        If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
'                           sEnd = rsDrillingRigBySpud.fields("Start_Section_Date")
'                        Else
'                           sEnd = rsDrillingRigBySpud.fields("End_Section_Date")
'                        End If
'
'                        If CDate(sAcuan) < CDate(sEnd) Then
'                           If CDate(sAcuan) > CDate(sSpud) Then
'                               sSpudBefore = sSpud
'                           End If
'                           decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpudBefore), CDate(sAcuan)) / 24)
'                           Exit Do
'                        Else
'                           If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
'                              decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sAcuan)) / 24)
'                           Else
'                              sEnd = rsDrillingRigBySpud.fields("End_Section_Date")
'                              decTotalSpud = decTotalSpud + CCur(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)
'                           End If
'
'                           If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
'                              sSpudBefore = rsDrillingRigBySpud.fields("Start_Section_Date")
'                           Else
'                              sSpudBefore = rsDrillingRigBySpud.fields("End_Section_Date")
'                           End If
'                        End If
'
'                        rsDrillingRigBySpud.MoveNext
'                     Loop
'                  End If
'               End If
'
'           End If
'
'
'           sDateDiff = Format(decTotalSpud, "##,##0.00")
'           frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'       End If
   
        
    '   Calculate Total Cost from Morning reports Table
      ''-----------------------------------------------
      ''YFC di remark diset saat objBatchType di Click
      ''-----------------------------------------------
'      If optBatchType(1) = True Then
'           Label59.Caption = "Days On Location"
'
'            'sSQL = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'               & "AS CountOfCost " _
'               & " FROM Morning_Report_Table " _
'               & " WHERE HoleId=" & SqlGUID(HoleId) 'WellID)
'           sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'               & "AS CountOfCost " _
'               & " FROM Morning_Report_Table, tblSidetrack " _
'               & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
'               & " AND tblSidetrack.WellID = " & SqlGUID(Current.Well.ID)
'           RWEB_Open
'           rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'           Set rs.ActiveConnection = Nothing
'           RWEB_Close
'
'           If (rs!CountOfCost) = 0 Then
'             txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'             txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'             lblCostPct.Caption = "0.0%"
'           Else
'             'txtTotalWellCost.Text = "" & "$" & CCur(rs![Total Cost])
'             'txtAvgDailyCost.Text = "$" & CCur(rs![Average Cost])
'             txtTotalWellCost.Text = Format(rs.fields("TotalCost").value, "Currency")
'             txtAvgDailyCost.Text = Format(rs.fields("AverageCost").value, "Currency")
'             If CCur(mskAFE_Amount.Text) > 0 Then
'               lblCostPct.Caption = Format(rs.fields("TotalCost").value / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'             Else
'               lblCostPct.Caption = "0.0%"
'             End If
'           End If
'
'         ' Days on Location
''           If (IsNull(dtpDate(3).value) = False) And (IsNull(dtpDate(0).value) = False) Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(3).value) / 24), "##,##0.00")
''               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
''           ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(3)) = True) Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
''               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
''           ElseIf IsNull(dtpDate(0).value) Then
''             frmWellEdit.txtTotalDaysOnLocation.Text = ""
''           End If
'
'           If (IsNull(dtpDate(6).value) = False) And (IsNull(dtpDate(0).value) = False) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(6).value) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(6)) = True) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf IsNull(dtpDate(0).value) Then
'             frmWellEdit.txtTotalDaysOnLocation.Text = ""
'           End If
'
'         ' Days on Contract
'
'
'           If (IsNull(dtpDate(5).value) = False) And (IsNull(dtpDate(4).value) = False) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, dtpDate(5).value) / 24), "##,##0.00")
'               frmWellEdit.txtDaysOnContract.Text = sDateDiff
'           ElseIf IsNull(dtpDate(4).value) = False Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, Now()) / 24), "##,##0.00")
'               frmWellEdit.txtDaysOnContract.Text = sDateDiff
'           ElseIf IsNull(dtpDate(4).value) Then
'             frmWellEdit.txtDaysOnContract.Text = ""
'           End If
'
'         ' Days from spud
'           If IsNull(dtpDate(1).value) = False And IsNull(dtpDate(3).value) = False Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, dtpDate(3).value) / 24), "##,##0.00")
'               frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'           ElseIf IsNull(dtpDate(1).value) = False Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, Now()) / 24), "##,##0.00")
'               frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'           ElseIf IsNull(dtpDate(1).value) Then
'               frmWellEdit.txtDaysFromSpud.Text = ""
'           End If
'
'           If rs.State <> adStateClosed Then
'               rs.Close
'           End If
'      Else
'         Dim rsDrillingPhase As ADODB.Recordset
'         Dim rsDrillingRig As ADODB.Recordset
'         Dim rsMorning As ADODB.Recordset
'
'         Dim intI As Integer
'         Dim sStart As String
'         Dim sEnd As String
'         Dim decTotalCost As Double
'         Dim intTotalDays As Integer
'         Dim decAverage As Double
'         Dim intTotalContract As Integer
'
'         Label59.Caption = "Total Days on Well"
'
'         sSql = "Select  Start_Section_Date, End_Section_Date From Drilling_Phase " _
'               & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & "" _
'               & " Order By Start_Section_Date Asc  "
'
'
'         RWEB_Open
'         Set rsDrillingPhase = New ADODB.Recordset
'         rsDrillingPhase.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'         Set rsDrillingPhase.ActiveConnection = Nothing
'         RWEB_Close
'
'         decTotalCost = 0
'         intTotalDays = 0
'         If rsDrillingPhase.RecordCount > 0 Then
'            rsDrillingPhase.MoveFirst
'            Do While Not rsDrillingPhase.EOF
'               sStart = Format(CDate(rsDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd")
'               sEnd = Format(CDate(rsDrillingPhase.fields("End_Section_Date")), "yyyy-MM-dd")
'
'               sSql = "Select SUM(Daily_Cost) as Daily_Cost  From Morning_Report_Table Where Report_Date between '" & sStart & "' and '" & sEnd & "'"
'
'               RWEB_Open
'               Set rsMorning = New ADODB.Recordset
'               rsMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'               Set rsMorning.ActiveConnection = Nothing
'               RWEB_Close
'
'               If rsMorning.RecordCount > 0 Then
'                  decTotalCost = decTotalCost + CDbl(rsMorning.fields("Daily_Cost"))
'                  intTotalDays = intTotalDays + (DateDiff("d", CDate(sStart), CDate(sEnd)))
'               End If
'
'               rsDrillingPhase.MoveNext
'            Loop
'
'            If Not IsNull(rs_WDS.fields("PreDrilling_Cost")) Then
'               decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PreDrilling_Cost"))
'            End If
'
'            If Not IsNull(rs_WDS.fields("PostDrilling_Cost")) Then
'               decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PostDrilling_Cost"))
'            End If
'
'            decAverage = decTotalCost / intTotalDays
'
'            txtTotalWellCost.Text = Format(decTotalCost, "Currency")
'            txtAvgDailyCost.Text = Format(decAverage, "Currency")
'            If CCur(mskAFE_Amount.Text) > 0 Then
'              lblCostPct.Caption = Format(decTotalCost / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'            Else
'              lblCostPct.Caption = "0.0%"
'            End If
'         Else
'            txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'            txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'            lblCostPct.Caption = "0.0%"
'         End If
'
'        frmWellEdit.txtTotalDaysOnLocation.Text = CStr(intTotalDays)
'
'      ' Days on Contract
'        sSql = "Select Date_Time_On_Contract, Date_Time_Off_Contract from Drilling_Rig  " _
'                & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " " _
'                & " Order By Rig_RT_Above_Datum Asc "
'
'         RWEB_Open
'         Set rsDrillingRig = New ADODB.Recordset
'         rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'         Set rsDrillingRig.ActiveConnection = Nothing
'         RWEB_Close
'         If rsDrillingRig.RecordCount > 0 Then
'             intTotalContract = 0
'             rsDrillingRig.MoveFirst
'             Do While Not rsDrillingRig.EOF
'                intTotalContract = intTotalContract + DateDiff("h", CDate(rsDrillingRig.fields("Date_Time_On_Contract")), CDate(rsDrillingRig.fields("Date_Time_Off_Contract"))) / 24
'
'                rsDrillingRig.MoveNext
'             Loop
'         End If
'
'         sDateDiff = Format(intTotalContract, "##,##0.00")
'         frmWellEdit.txtDaysOnContract.Text = sDateDiff
'
'      ' Days from spud
'        If IsNull(dtpDate(1).value) = False And IsNull(dtpDate(3).value) = False Then
'            sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, dtpDate(3).value) / 24), "##,##0.00")
'            frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'        ElseIf IsNull(dtpDate(1).value) = False Then
'            sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, Now()) / 24), "##,##0.00")
'            frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'        ElseIf IsNull(dtpDate(1).value) Then
'            frmWellEdit.txtDaysFromSpud.Text = ""
'        End If
'
''        If rsDrillingPhase.State <> adStateClosed Then
''            rsDrillingPhase.Close
''        End If
''
''        If rsDrillingRig.State <> adStateClosed Then
''            rsDrillingRig.Close
''        End If
''
''        If rsMorning.State <> adStateClosed Then
''            rsMorning.Close
''        End If
'      End If
       ''-----------------------------------------------
        
      End If
      
         
        ' setup Current Status combo
        InitGridCombo dbStatus(0)
        InitGridCombo dbStatus(1)
      
        sSql = "SELECT WellClassID, Class_Name, Class_Type " _
          & " FROM LU_Well_Classification " _
          & " ORDER BY Class_Type, Class_Name"
        
'        RWEB_Open
'        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'        Set rs.ActiveConnection = Nothing
'        RWEB_Close
        
        'YFC 20240108 Update Methode GetDisconnectedRecordset
        Set rs = New ADODB.Recordset
        Set rs = GetDisconnectedRecordset(sSql)
        
        rs.Filter = "Class_Type = " & SqlChar("S")
        'cboStatus(0).Clear
        'cboStatus(0).Column() = rs.GetRows
        Set cItem = New TrueDBGrid80.ValueItem
        dbStatus(0).Columns(0).ValueItems.Clear
        rs.MoveFirst
        Do While Not rs.EOF
            cItem.Value = rs!WellClassID
            cItem.DisplayValue = rs!Class_Name
            dbStatus(0).Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
'        If Not IsNull(rs_WDS.Fields("StatusID")) Then
'            dbStatus(0).Columns(0).Value = rs_WDS.Fields("StatusID")
'        End If
        
        'If Not IsNull(rs_WDS.Fields("StatusID")) Then
        '  For i = 0 To cboStatus(0).ListCount - 1
        '    If cboStatus(0).Column(0, i) = rs_WDS.Fields("StatusID") Then
        '      cboStatus(0).ListIndex = i
        '      Exit For
        '    End If
        '  Next
        'End If
        
    ' setup Well Purpose combo
        rs.Filter = "Class_Type = " & SqlChar("P")
        'cboStatus(1).Clear
        'cboStatus(1).Column() = rs.GetRows
        Set cItem = New TrueDBGrid80.ValueItem
        dbStatus(1).Columns(0).ValueItems.Clear
        rs.MoveFirst
        Do While Not rs.EOF
            cItem.Value = rs!WellClassID
            cItem.DisplayValue = rs!Class_Name
            dbStatus(1).Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
'        If Not IsNull(rs_WDS.Fields("PurposeID")) Then
'            dbStatus(1).Columns(0).Value = rs_WDS.Fields("PurposeID")
'        End If
        'If Not IsNull(rs_WDS.Fields("PurposeID")) Then
        '  For i = 0 To cboStatus(1).ListCount - 1
        '    If cboStatus(1).Column(0, i) = rs_WDS.Fields("PurposeID") Then
        '      cboStatus(1).ListIndex = i
        '      Exit For
        '    End If
        '  Next
        'End If
      
        If rs.State <> adStateClosed Then
            rs.Close
        End If
        Set rs = Nothing
        
        'Bind Status
        Set xStatus = New XArrayDB
        xStatus.ReDim 0, 0, 0, 0
        
        If Not IsNull(rs_WDS.Fields("StatusID")) And dbStatus(0).Columns(0).ValueItems.Count > 0 Then
            xStatus(0, 0) = rs_WDS.Fields("StatusID")
        End If
            
        Set dbStatus(0).Array = xStatus
        dbStatus(0).ReBind
        
        'Bind Purpose
        Set xPurpose = New XArrayDB
        xPurpose.ReDim 0, 0, 0, 0
        
        If Not IsNull(rs_WDS.Fields("PurposeID")) And dbStatus(1).Columns(0).ValueItems.Count > 0 Then
            xPurpose(0, 0) = rs_WDS.Fields("PurposeID")
        End If
            
        Set dbStatus(1).Array = xPurpose
        dbStatus(1).ReBind
        
'Sidetrack information
'----------------------
Dim sSiesmicRef As String
Dim dtDateTDReached As Date

        Set rs = New ADODB.Recordset
        sSql = "SELECT ParentHoleID,Sidetrack,WellType,Lat_Deg,Lat_Min,Lat_Sec,Long_Deg,Long_Min,Long_Sec, " _
            & " Primary_Objective,Secondary_Objective,Seismic_Ref,DateTDReached,PlayType,StatusID, " _
            & " Planned_TD_MDRT, Planned_TD_TVDSS, PostDrill_TD_MDRT, PostDrill_TD_TVDSS, " _
            & " Easting, Northing, Plugback_TD_MD,PurposeID " _
            & " FROM tblSideTrack WHERE HoleID = " & SqlGUID(Current.Well.HoleID)
'        RWEB_Open
'        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'        Set rs.ActiveConnection = Nothing
'        RWEB_Close

        'YFC 20240108 Update Methode GetDisconnectedRecordset
        Set rs = New ADODB.Recordset
        Set rs = GetDisconnectedRecordset(sSql)

        sParentHoleID = ""
        lSidetrack = 0
        If Not IsNull(rs.Fields("ParentHoleID").Value) Then
            sParentHoleID = rs.Fields("ParentHoleID").Value
        End If
        If Not IsNull(rs.Fields("Sidetrack").Value) Then
            lSidetrack = rs.Fields("Sidetrack").Value
        End If
        
        If lSidetrack = 0 Then
            txtWellType.Locked = (Not bWriteOK)
            txtWellType.BackColor = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
        End If
        
        If Not IsNull(rs.Fields("WellType").Value) Then
            txtWellType.Text = rs.Fields("WellType").Value
        Else
            txtWellType.Text = ""
        End If
        
        If lSidetrack <> 0 Then
            txtWellType.Locked = True
        End If
        
        If lSidetrack <> 0 Then
            txtObj(1).Text = IIf(IsNull(rs.Fields("Primary_Objective")), "", rs.Fields("Primary_Objective"))
            txtObj(2).Text = IIf(IsNull(rs.Fields("Secondary_Objective")), "", rs.Fields("Secondary_Objective"))
            txtObj(3) = IIf(IsNull(rs.Fields("PlayType")), "", rs.Fields("PlayType"))
            txtGeo(6).Text = IIf(IsNull(rs.Fields("Seismic_Ref")), "", rs.Fields("Seismic_Ref"))
            
            dtpDate(2).Value = Now()
            'Update 20250125 YFC tambahkan kondisi pengambilan tanggal td reached
            If optBatchType(1).Value = True Then
               dtpDate(2).Value = rs.Fields("DateTDReached").Value
            Else
               dtpDate(2).Value = Persistence.GetDateTimeTDReached()
            End If
            
            'Bind Status
            Set xStatus = New XArrayDB
            xStatus.ReDim 0, 0, 0, 0
            
            If Not IsNull(rs.Fields("StatusID").Value) And dbStatus(0).Columns(0).ValueItems.Count > 0 Then
                xStatus(0, 0) = rs.Fields("StatusID").Value
            End If
                
            Set dbStatus(0).Array = xStatus
            dbStatus(0).ReBind
        
            'Bind Purpose
            Set xPurpose = New XArrayDB
            xPurpose.ReDim 0, 0, 0, 0
            
            If Not IsNull(rs.Fields("PurposeID").Value) And dbStatus(1).Columns(0).ValueItems.Count > 0 Then
                xPurpose(0, 0) = rs.Fields("PurposeID").Value
            End If
                
            Set dbStatus(1).Array = xPurpose
            dbStatus(1).ReBind
            
            X = cu.getX("tblSidetrack", "Planned_TD_MDRT", rs.Fields("Planned_TD_MDRT").Value)
            'lblPlanned_TD.Caption = Mid(lblPlanned_TD.Caption, 1, InStr(lblPlanned_TD.Caption, _
              "(x")) & cu.Label & " " & Mid(lblPlanned_TD.Caption, InStr(lblPlanned_TD.Caption, _
              "(x") + 3)
            txtObj(4) = IIf(IsNull(X), "", Format(X, "#.00"))
            txtObj(4).Tag = txtObj(4).Text
            
            X = cu.getX("tblSidetrack", "Planned_TD_TVDSS", rs.Fields("Planned_TD_TVDSS").Value)
            'lblPlanned_TVDSS.Caption = Mid(lblPlanned_TVDSS.Caption, 1, InStr(lblPlanned_TVDSS.Caption, _
              "(x")) & cu.Label & " " & Mid(lblPlanned_TVDSS.Caption, InStr(lblPlanned_TVDSS.Caption, _
              "(x") + 3)
            txtObj(5) = IIf(IsNull(X), "", Format(X, "#.00"))
            txtObj(5).Tag = txtObj(5).Text
        
            X = cu.getX("tblSidetrack", "PostDrill_TD_MDRT", rs.Fields("PostDrill_TD_MDRT").Value)
            'lblPost_Drill_TD.Caption = Mid(lblPost_Drill_TD.Caption, 1, InStr(lblPost_Drill_TD.Caption, _
              "(x")) & cu.Label & " " & Mid(lblPost_Drill_TD.Caption, InStr(lblPost_Drill_TD.Caption, _
              "(x") + 3)
            txtObj(7) = IIf(IsNull(X), "", Format(X, "#.00"))
            txtObj(7).Tag = txtObj(7).Text
            
            
            X = cu.getX("tblSidetrack", "PostDrill_TD_TVDSS", rs.Fields("PostDrill_TD_TVDSS").Value)
            'lblPost_Drill_TVDSS.Caption = Mid(lblPost_Drill_TVDSS.Caption, 1, InStr(lblPost_Drill_TVDSS.Caption, _
              "(x")) & cu.Label & " " & Mid(lblPost_Drill_TVDSS.Caption, InStr(lblPost_Drill_TVDSS.Caption, _
              "(x") + 3)
            txtObj(8) = IIf(IsNull(X), "", Format(X, "#.00"))
            txtObj(8).Tag = txtObj(8).Text
        
            X = cu.getX("tblSidetrack", "Plugback_TD_MD", rs.Fields("Plugback_TD_MD").Value)
            'lblPlugback_TD_MD.Caption = Mid(lblPlugback_TD_MD.Caption, 1, InStr(lblPlugback_TD_MD.Caption, _
              "(x")) & cu.Label & " " & Mid(lblPlugback_TD_MD.Caption, InStr(lblPlugback_TD_MD.Caption, _
              "(x") + 3)
            txtObj(6) = IIf(IsNull(X), "", Format(X, "#.00"))
            txtObj(6).Tag = txtObj(6).Text
            
        End If
        
        txtGeo(20) = IIf(IsNull(rs.Fields("Lat_Deg")), "", Abs(rs.Fields("Lat_Deg")))
        If Not IsNull(rs.Fields("Lat_Deg")) Then
          If rs.Fields("Lat_Deg") < 0 Then
            cboHemiBottom.ListIndex = 1
          Else
            cboHemiBottom.ListIndex = 0
          End If
        End If
        
        txtGeo(23) = IIf(IsNull(rs.Fields("Long_Deg")), "", Abs(rs.Fields("Long_Deg")))
        If Not IsNull(rs.Fields("Long_Deg")) Then
          If rs.Fields("Long_Deg") < 0 Then
            cboMeriBottom.ListIndex = 1
          Else
            cboMeriBottom.ListIndex = 0
          End If
        End If
        
        txtGeo(21) = IIf(IsNull(rs.Fields("Lat_Min")), "", rs.Fields("Lat_Min"))
        txtGeo(22) = IIf(IsNull(rs.Fields("Lat_Sec")), "", Format(rs.Fields("Lat_Sec"), "#.00000"))
        
        txtGeo(24) = IIf(IsNull(rs.Fields("Long_Min")), "", rs.Fields("Long_Min"))
        txtGeo(25) = IIf(IsNull(rs.Fields("Long_Sec")), "", Format(rs.Fields("Long_Sec"), "#.00000"))

        txtGeo(4) = IIf(IsNull(rs.Fields("Easting")), "", Format(rs.Fields("Easting"), "#.000"))
        txtGeo(5) = IIf(IsNull(rs.Fields("Northing")), "", Format(rs.Fields("Northing"), "#.000"))
   
'     this sub tests if coordinate-conversion buttons can be enabled
      CheckGeo
    
      'wyn - 29/07/2003
      db_Load_Projects
      
      'wyn - 01/09/2003
'If bUsingPlatform Then
      If Not IsNull(rs_WDS.Fields("Slot_ID").Value) Then
         db_Load_Slot rs_WDS.Fields("Slot_ID").Value, PlatformSlot_1
'         txtWell(10).Text = lrs_Recordset.Fields("Platform_Name").Value & " / Slot-" & lrs_Recordset.Fields("Slot_Number").Value & " - " & lrs_Recordset.Fields("Slot_Name").Value
'         txtWell(10).Tag = lrs_Recordset.Fields("Slot_ID").Value
         
      Else
         txtWell(10).Text = ""
         txtWell(10).Tag = ""
      End If

'End If
      
exit_sub:
    ReleaseObject cItem
    ReleaseObject rs
    RWEB_Close
    
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".Initialise"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
  
End Sub

Private Function getDays(ByVal pStartDate As String, ByVal pEndDate As String) As Double
   Dim dblSecond As Double
   Dim dblHours As Double
   Dim dblDays As Double
   
   dblSecond = DateDiff("s", CDate(pStartDate), CDate(pEndDate))
   dblHours = dblSecond / 3600
   dblDays = dblHours / 24
   
   getDays = dblDays
End Function
Private Function validateBatchDrilling() As String
   Dim sSql As String
   Dim rs As ADODB.Recordset
   Dim result As String
   
   If optBatchType(1).Value = True Then
      sSql = "Select Count(Phase) as DrillingCount from Drilling_Phase where holeid = " & SqlGUID(Current.Well.HoleID) & " "
                  
'      RWEB_Open
'      Set rs = New ADODB.Recordset
'      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
      
      'YFC 20240108 Update Methode GetDisconnectedRecordset
      Set rs = New ADODB.Recordset
      Set rs = GetDisconnectedRecordset(sSql)
        
      result = ""
      If rs.RecordCount > 0 Then
         If CInt(rs.Fields("DrillingCount").Value) > 0 Then
            result = "Cannot change into non-batch drilling because phase data exist with more than 1 entry."
         End If
      End If
   End If
   
   
   validateBatchDrilling = result
End Function


Private Sub SaveGeo()
Dim bError As Boolean
Dim i As Integer
Dim rs_mainhole As ADODB.Recordset
Dim sSql As String
Dim mhDataChanged As Boolean
Dim ok2update As Boolean

    
    On Error GoTo err_handler
    
    If (Not bWriteOK) Then Exit Sub
    mhDataChanged = False
    
    
  ' Perform the validation
    bError = ValidateTabs
    ValidError = bError
    
    If Not (bError) Then
        
        Retval = ok
        EditWell_Result = ok
      
       'WellDataSource.UpdateRecord
       'rs_WDS.Edit
      
      
        UpdateFieldString rs_WDS.Fields("Well"), txtWell(0).Text
        UpdateFieldString rs_WDS.Fields("Contract_Operator"), txtWell(1).Text
        UpdateFieldString rs_WDS.Fields("Field"), txtWell(2).Text
        UpdateFieldString rs_WDS.Fields("County"), txtWell(3).Text
        UpdateFieldString rs_WDS.Fields("Licence_Number"), txtWell(4).Text
        UpdateFieldString rs_WDS.Fields("State"), txtWell(5).Text
        UpdateFieldString rs_WDS.Fields("Province"), txtWell(6).Text
        UpdateFieldString rs_WDS.Fields("UWI"), txtWell(7).Text
        UpdateFieldString rs_WDS.Fields("API"), txtWell(8).Text
        UpdateFieldString rs_WDS.Fields("Location"), txtWell(9).Text
        UpdateFieldString rs_WDS!Permit, txtWell(11).Text
        UpdateFieldString rs_WDS!Basin, txtWell(12).Text    '//ARS-20110823
        '//YFC-20230103
        If optBatchType(0).Value = True Then
            UpdateFieldString rs_WDS!IsBatchDrilling, True
        Else
            UpdateFieldString rs_WDS!IsBatchDrilling, False
        End If
        
        'wyn 1/09/2003
'If bUsingPlatform Then
        UpdateFieldString rs_WDS.Fields("Slot_ID"), txtWell(10).Tag
'End If
        'If cboCountry.ListIndex > 0 Then
        '    rs_WDS.Fields("Country_Id") = cboCountry
        'End If

        On Error Resume Next
        UpdateFieldString rs_WDS.Fields("Country_Id"), dbCountry.Columns(0).Value
        'If rs_WDS.Fields("Country_Id") <> dbCountry.Columns(0).value Then
        '    rs_WDS.Fields("Country_Id") = dbCountry.Columns(0).value
        'End If
        
        'wyn 29/07/2003
        UpdateFieldString rs_WDS.Fields("Project_Id"), dbProjects.Columns(0).Value
        On Error GoTo err_handler


        'If rs_WDS.Fields("Cost_Code") <> txtCostCode Then
        '    rs_WDS.Fields("Cost_Code") = txtCostCode
        'End If
        UpdateFieldString rs_WDS.Fields("Cost_Code"), txtCostCode.Text
        
        If Len(mskAFE_Amount.Text) > 0 Then
            If Not IsNull(rs_WDS.Fields("AFE_Amount")) Then
                If rs_WDS.Fields("AFE_Amount") <> CCur(mskAFE_Amount.Text) Then
                    rs_WDS.Fields("AFE_Amount") = CCur(mskAFE_Amount.Text)
                End If
            Else
                rs_WDS.Fields("AFE_Amount") = CCur(mskAFE_Amount.Text)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("AFE_Amount")) Then
                rs_WDS.Fields("AFE_Amount").Value = Null
            End If
        End If
        
        If Len(txtGeo(0)) > 0 Then
        
            updateComboListindexByText cboHemi   '//ARS-20111220
        
            If Not IsNull(rs_WDS.Fields("Lat_Deg")) Then
                If rs_WDS.Fields("Lat_Deg") <> val(IIf(cboHemi.ListIndex = 1, -txtGeo(0), txtGeo(0))) Then
                    rs_WDS.Fields("Lat_Deg") = IIf(cboHemi.ListIndex = 1, -txtGeo(0), txtGeo(0))
                End If
            Else
                rs_WDS.Fields("Lat_Deg") = IIf(cboHemi.ListIndex = 1, -txtGeo(0), txtGeo(0))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Lat_Deg")) Then
                rs_WDS.Fields("Lat_Deg") = Null
            End If
        End If
        
        If Len(txtGeo(15)) > 0 Then
            If Not IsNull(rs_WDS.Fields("Lat_Min")) Then
                If rs_WDS.Fields("Lat_Min") <> val(txtGeo(15)) Then
                    rs_WDS.Fields("Lat_Min") = txtGeo(15)
                End If
            Else
                rs_WDS.Fields("Lat_Min") = txtGeo(15)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Lat_Min")) Then
                rs_WDS.Fields("Lat_Min") = Null
            End If
        End If
        If Len(txtGeo(17)) > 0 Then
            If Not IsNull(rs_WDS.Fields("Lat_Sec")) Then
                If rs_WDS.Fields("Lat_Sec") <> val(txtGeo(17)) Then
                    rs_WDS.Fields("Lat_Sec") = txtGeo(17)
                End If
            Else
                rs_WDS.Fields("Lat_Sec") = txtGeo(17)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Lat_Sec")) Then
                rs_WDS.Fields("Lat_Sec") = Null
            End If
        End If
        If Len(txtGeo(1)) > 0 Then
            
            updateComboListindexByText cboMeri  '//ARS-20111220
            
            If Not IsNull(rs_WDS.Fields("Long_Deg")) Then
                If rs_WDS.Fields("Long_Deg") <> val(IIf(cboMeri.ListIndex = 1, -txtGeo(1), txtGeo(1))) Then
                    rs_WDS.Fields("Long_Deg") = IIf(cboMeri.ListIndex = 1, -txtGeo(1), txtGeo(1))
                End If
            Else
                rs_WDS.Fields("Long_Deg") = IIf(cboMeri.ListIndex = 1, -txtGeo(1), txtGeo(1))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Long_Deg")) Then
                rs_WDS.Fields("Long_Deg") = Null
            End If
        End If

        If Len(txtGeo(14)) > 0 Then
            If Not IsNull(rs_WDS.Fields("Long_Min")) Then
                If rs_WDS.Fields("Long_Min") <> val(txtGeo(14)) Then
                    rs_WDS.Fields("Long_Min") = txtGeo(14)
                End If
            Else
                rs_WDS.Fields("Long_Min") = txtGeo(14)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Long_Min")) Then
                rs_WDS.Fields("Long_Min") = Null
            End If
        End If
        If Len(txtGeo(16)) > 0 Then
            If Not IsNull(rs_WDS.Fields("Long_Sec")) Then
                If rs_WDS.Fields("Long_Sec") <> val(txtGeo(16)) Then
                    rs_WDS.Fields("Long_Sec") = txtGeo(16)
                End If
            Else
                rs_WDS.Fields("Long_Sec") = txtGeo(16)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Long_Sec")) Then
                rs_WDS.Fields("Long_Sec") = Null
            End If
        End If
        If Len(txtGeo(2)) > 0 Then
            If Not IsNull(rs_WDS.Fields("Easting")) Then
                If rs_WDS.Fields("Easting") <> val(txtGeo(2)) Then
                    rs_WDS.Fields("Easting") = txtGeo(2)
                End If
            Else
                rs_WDS.Fields("Easting") = txtGeo(2)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Easting")) Then
                rs_WDS.Fields("Easting") = Null
            End If
        End If
        If Len(txtGeo(3)) > 0 Then
        
            updateComboListindexByText cboNHemi  '//ARS-20111220
        
            If Not IsNull(rs_WDS.Fields("Northing")) Then
                If rs_WDS.Fields("Northing") <> val(IIf(cboNHemi.ListIndex = 1, -txtGeo(3), txtGeo(3))) Then
                    rs_WDS.Fields("Northing") = IIf(cboNHemi.ListIndex = 1, -txtGeo(3), txtGeo(3))
                End If
            Else
                rs_WDS.Fields("Northing") = IIf(cboNHemi.ListIndex = 1, -txtGeo(3), txtGeo(3))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Northing")) Then
                rs_WDS.Fields("Northing") = Null
            End If
        End If
        
        'If cboElevationType.ListIndex >= 0 Then
        '  rs_WDS.Fields("WEAuto") = cboElevationType
        'End If
        On Error Resume Next
        UpdateFieldString rs_WDS.Fields("WEAuto"), dbElevationType.Columns(0).Value
        'If Not IsNull(rs_WDS.Fields("WEAuto")) Then
        '    If rs_WDS.Fields("WEAuto") <> dbElevationType.Columns(0).value Then
        '        rs_WDS.Fields("WEAuto") = dbElevationType.Columns(0).value
        '    End If
        'Else
        '    rs_WDS.Fields("WEAuto") = dbElevationType.Columns(0).value
        'End If
        On Error GoTo err_handler
        
'       rs_WDS.Fields("UTM_Zone") = IIf(Len(txtGeo(5)) > 0, txtGeo(5), Null)
        
        
        If Len(Trim(txtGeo(7))) > 0 Then
            If Not IsNull(rs_WDS.Fields("Permanent_Datum")) Then
                If txtGeo(7).Text <> txtGeo(7).Tag Then
                    rs_WDS.Fields("Permanent_Datum") = cu.storeY("Well_Table", "Permanent_Datum", txtGeo(7))
                End If
            Else
                rs_WDS.Fields("Permanent_Datum") = cu.storeY("Well_Table", "Permanent_Datum", txtGeo(7))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Permanent_Datum")) Then
                rs_WDS.Fields("Permanent_Datum") = Null
            End If
        End If
        
        If Len(Trim(txtGeo(8))) > 0 Then
            If Not IsNull(rs_WDS.Fields("Rig_KB_above_Datum")) Then
                If txtGeo(8).Text <> txtGeo(8).Tag Then
                    rs_WDS.Fields("Rig_KB_above_Datum") = cu.storeY("Well_Table", "Rig_KB_above_Datum", txtGeo(8))
                End If
            Else
                rs_WDS.Fields("Rig_KB_above_Datum") = cu.storeY("Well_Table", "Rig_KB_above_Datum", txtGeo(8))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Rig_KB_above_Datum")) Then
                rs_WDS.Fields("Rig_KB_above_Datum") = Null
            End If
        End If
        
        If Len(Trim(txtGeo(9))) > 0 Then
            If Not IsNull(rs_WDS.Fields("Rig_RT_above_Datum")) Then
                If txtGeo(9).Text <> txtGeo(9).Tag Then
                    rs_WDS.Fields("Rig_RT_above_Datum") = cu.storeY("Well_Table", "Rig_RT_above_Datum", txtGeo(9))
                End If
            Else
                rs_WDS.Fields("Rig_RT_above_Datum") = cu.storeY("Well_Table", "Rig_RT_above_Datum", txtGeo(9))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Rig_RT_above_Datum")) Then
                rs_WDS.Fields("Rig_RT_above_Datum") = Null
            End If
        End If
        
        If Len(Trim(txtGeo(10))) > 0 Then
            If Not IsNull(rs_WDS.Fields("GL_Elevation")) Then
                If txtGeo(10).Text <> txtGeo(10).Tag Then
                    rs_WDS.Fields("GL_Elevation") = cu.storeY("Well_Table", "GL_Elevation", txtGeo(10))
                End If
            Else
                rs_WDS.Fields("GL_Elevation") = cu.storeY("Well_Table", "GL_Elevation", txtGeo(10))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("GL_Elevation")) Then
                rs_WDS.Fields("GL_Elevation") = Null
            End If
        End If
        
 '      MsgBox "Off-Shore = " & optOffShore(1).Value & "; On-shore = " & optOffShore(0).Value
        'rs_WDS.Fields("OffShore").Value = IIf(optOffShore(1).Value = True, 1, 0)
        
        If optOffShore(1).Value = True Then
            If Not IsNull(rs_WDS.Fields("OffShore").Value) Then
                If rs_WDS.Fields("OffShore").Value <> True Then
                    rs_WDS.Fields("OffShore").Value = 1
                End If
            Else
                rs_WDS.Fields("OffShore").Value = 1
            End If
        Else
            If Not IsNull(rs_WDS.Fields("OffShore").Value) Then
                If rs_WDS.Fields("OffShore").Value <> False Then
                    rs_WDS.Fields("OffShore").Value = 0
                End If
            Else
                rs_WDS.Fields("OffShore").Value = 0
            End If
        End If
        
        If Len(Trim(txtGeo(11))) > 0 Then
            If Not IsNull(rs_WDS.Fields("Water_Depth")) Then
                If txtGeo(11).Text <> txtGeo(11).Tag Then
                    rs_WDS.Fields("Water_Depth") = cu.storeY("Well_Table", "Water_Depth", txtGeo(11))
                End If
            Else
                rs_WDS.Fields("Water_Depth") = cu.storeY("Well_Table", "Water_Depth", txtGeo(11))
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Water_Depth")) Then
                rs_WDS.Fields("Water_Depth") = Null
            End If
        End If
        
        If Len(Trim(txtGeo(12))) > 0 Then
            If Not IsNull(rs_WDS.Fields("UTM_Zone")) Then
                If rs_WDS.Fields("UTM_Zone") <> txtGeo(12) Then
                    rs_WDS.Fields("UTM_Zone") = txtGeo(12)
                End If
            Else
                rs_WDS.Fields("UTM_Zone") = txtGeo(12)
            End If
        Else
            If Not IsNull(rs_WDS.Fields("UTM_Zone")) Then
                rs_WDS.Fields("UTM_Zone") = Null
            End If
        End If
        
        'If cboContractorName.ListIndex >= 0 Then
        If txtService.Text <> "" Then
            If Not IsNull(rs_WDS.Fields("ContractorTypeLinkId")) Then
                If rs_WDS.Fields("ContractorTypeLinkId") <> dbService.Columns(0).Value Then
                    rs_WDS.Fields("ContractorTypeLinkId") = dbService.Columns(0).Value
                End If
            Else
                rs_WDS.Fields("ContractorTypeLinkId") = dbService.Columns(0).Value
            End If
        Else
            If Not IsNull(rs_WDS.Fields("ContractorTypeLinkId")) Then
                rs_WDS.Fields("ContractorTypeLinkId") = Null
            End If
        End If
        'End If
        
        'If rs_WDS.Fields("Rig_Name") <> txtGeo(13) Then
        '    rs_WDS.Fields("Rig_Name") = txtGeo(13)
        'End If
        UpdateFieldString rs_WDS.Fields("Rig_Name"), txtGeo(13).Text
        
        If lSidetrack = 0 Then
            'If rs_WDS.Fields("Seismic_Reference") <> txtGeo(6) Then
            '    rs_WDS.Fields("Seismic_Reference") = txtGeo(6)
            'End If
            UpdateFieldString rs_WDS.Fields("Seismic_Reference"), txtGeo(6).Text
            
            'rs_WDS.Fields("Designation") = txtObj(0)
            'If rs_WDS.Fields("Primary_Objective") <> txtObj(1) Then
            '    rs_WDS.Fields("Primary_Objective") = txtObj(1)
            'End If
            UpdateFieldString rs_WDS.Fields("Primary_Objective"), txtObj(1).Text
            
            'If rs_WDS.Fields("Secondary_Objective") <> txtObj(2) Then
            '    rs_WDS.Fields("Secondary_Objective") = txtObj(2)
            'End If
            UpdateFieldString rs_WDS.Fields("Secondary_Objective"), txtObj(2).Text
            
            'If rs_WDS.Fields("Play_Type") <> txtObj(3) Then
            '    rs_WDS.Fields("Play_Type") = txtObj(3)
            'End If
            UpdateFieldString rs_WDS.Fields("Play_Type"), txtObj(3).Text
        End If
        
        If lSidetrack = 0 Then
            If Len(txtObj(4)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Planned_TD")) Then
                    If txtObj(4).Text <> txtObj(4).Tag Then
                        rs_WDS.Fields("Planned_TD") = cu.storeY("Well_Table", "Planned_TD", txtObj(4))
                    End If
                Else
                    rs_WDS.Fields("Planned_TD") = cu.storeY("Well_Table", "Planned_TD", txtObj(4))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Planned_TD")) Then
                    rs_WDS.Fields("Planned_TD") = Null
                End If
            End If
            
            If Len(txtObj(5)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Planned_TVDSS")) Then
                    If txtObj(5).Text <> txtObj(5).Tag Then
                        rs_WDS.Fields("Planned_TVDSS") = cu.storeY("Well_Table", "Planned_TVDSS", txtObj(5))
                    End If
                Else
                    rs_WDS.Fields("Planned_TVDSS") = cu.storeY("Well_Table", "Planned_TVDSS", txtObj(5))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Planned_TVDSS")) Then
                    rs_WDS.Fields("Planned_TVDSS") = Null
                End If
            End If
            
            If Len(txtObj(6)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Plugback_TD_MD")) Then
                    If txtObj(6).Text <> txtObj(6).Tag Then
                        rs_WDS.Fields("Plugback_TD_MD") = cu.storeY("Well_Table", "Plugback_TD_MD", txtObj(6))
                    End If
                Else
                    rs_WDS.Fields("Plugback_TD_MD") = cu.storeY("Well_Table", "Plugback_TD_MD", txtObj(6))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Plugback_TD_MD")) Then
                    rs_WDS.Fields("Plugback_TD_MD") = Null
                End If
            End If
            
            If Len(txtObj(7)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Post_Drill_TD")) Then
                    If txtObj(7).Text <> txtObj(7).Tag Then
                        rs_WDS.Fields("Post_Drill_TD") = cu.storeY("Well_Table", "Post_Drill_TD", txtObj(7))
                    End If
                Else
                    rs_WDS.Fields("Post_Drill_TD") = cu.storeY("Well_Table", "Post_Drill_TD", txtObj(7))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Post_Drill_TD")) Then
                    rs_WDS.Fields("Post_Drill_TD") = Null
                End If
            End If
            
            If Len(txtObj(8)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Post_Drill_TVDSS")) Then
                    If txtObj(8).Text <> txtObj(8).Tag Then
                        rs_WDS.Fields("Post_Drill_TVDSS") = cu.storeY("Well_Table", "Post_Drill_TVDSS", txtObj(8))
                    End If
                Else
                    rs_WDS.Fields("Post_Drill_TVDSS") = cu.storeY("Well_Table", "Post_Drill_TVDSS", txtObj(8))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Post_Drill_TVDSS")) Then
                    rs_WDS.Fields("Post_Drill_TVDSS") = Null
                End If
            End If
            
            
            
            'ARS-20120828
            If Len(txtObj(9)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Logger_TD")) Then
                    If txtObj(9).Text <> txtObj(9).Tag Then
                        rs_WDS.Fields("Logger_TD") = cu.storeY("Well_Table", "Logger_TD", txtObj(9))
                    End If
                Else
                    rs_WDS.Fields("Logger_TD") = cu.storeY("Well_Table", "Logger_TD", txtObj(9))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Logger_TD")) Then
                    rs_WDS.Fields("Logger_TD") = Null
                End If
            End If
            
            If Len(txtObj(10)) > 0 Then
                If Not IsNull(rs_WDS.Fields("Logger_TVDSS")) Then
                    If txtObj(10).Text <> txtObj(10).Tag Then
                        rs_WDS.Fields("Logger_TVDSS") = cu.storeY("Well_Table", "Logger_TVDSS", txtObj(10))
                    End If
                Else
                    rs_WDS.Fields("Logger_TVDSS") = cu.storeY("Well_Table", "Logger_TVDSS", txtObj(10))
                End If
            Else
                If Not IsNull(rs_WDS.Fields("Logger_TVDSS")) Then
                    rs_WDS.Fields("Logger_TVDSS") = Null
                End If
            End If
            'end of ARS-20120828
        End If
        
        On Error Resume Next
        If lSidetrack = 0 Then
            'If rs_WDS.Fields("StatusID") <> dbStatus(0).Columns(0).value Then 'cboStatus(0)
            '    rs_WDS.Fields("StatusID") = dbStatus(0).Columns(0).value 'cboStatus(0)
            'End If
            UpdateFieldString rs_WDS.Fields("StatusID"), dbStatus(0).Columns(0).Value
            
            'If rs_WDS.Fields("PurposeID") <> dbStatus(1).Columns(0).value Then 'cboStatus(1)
            '    rs_WDS.Fields("PurposeID") = dbStatus(1).Columns(0).value 'cboStatus(1)
            'End If
            UpdateFieldString rs_WDS.Fields("PurposeID"), dbStatus(1).Columns(0).Value
        End If
        
        On Error GoTo err_handler
        
               
        'If rs_WDS.Fields("Ellipsoid_Id") <> xDatum(1, 4) Then
        '    rs_WDS.Fields("Ellipsoid_Id") = xDatum(1, 4)
        'End If
        UpdateFieldString rs_WDS.Fields("Ellipsoid_Id"), xDatum(1, 4)
        'If rs_WDS.Fields("Datum_Id") <> xDatum(1, 5) Then
        '    rs_WDS.Fields("Datum_Id") = xDatum(1, 5)
        'End If
        UpdateFieldString rs_WDS.Fields("Datum_Id"), xDatum(1, 5)

        If Len(rtfGeoSummary.Text) > 0 Then
            If Not IsNull(rs_WDS.Fields("Geological_Summary")) Then
                If rs_WDS.Fields("Geological_Summary").Value <> rtfGeoSummary.TextRTF Then
                    rs_WDS.Fields("Geological_Summary").AppendChunk rtfGeoSummary
                End If
            Else
                rs_WDS.Fields("Geological_Summary").AppendChunk rtfGeoSummary
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Geological_Summary")) Then
                rs_WDS.Fields("Geological_Summary") = Null
            End If
        End If
        If Len(rtfDrilling.Text) > 0 Then
            If Not IsNull(rs_WDS.Fields("Drilling_Summary")) Then
                If rs_WDS.Fields("Drilling_Summary").Value <> rtfDrilling.TextRTF Then
                    rs_WDS.Fields("Drilling_Summary").AppendChunk rtfDrilling
                End If
            Else
                rs_WDS.Fields("Drilling_Summary").AppendChunk rtfDrilling
            End If
        Else
            If Not IsNull(rs_WDS.Fields("Drilling_Summary")) Then
                rs_WDS.Fields("Drilling_Summary") = Null
            End If
        End If
        
        
            ' Commit dates to recordset.
            For i = 0 To 6
              
              ok2update = False
              
              Select Case i
                Case 0
                  If ((IsNull(rs_WDS.Fields("Date_On_Location").Value) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("Date_On_Location") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("Date_On_Location").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                    rs_WDS.Fields("Date_On_Location") = dtpDate(i).Value
                  End If
                Case 1
                  If ((IsNull(rs_WDS.Fields("Spud_Date")) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("Spud_Date") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("Spud_Date").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                      rs_WDS.Fields("Spud_Date") = dtpDate(i).Value
                  End If
                Case 2
                    If lSidetrack = 0 Then
                        If ((IsNull(rs_WDS.Fields("Date_TD_Reached")) = False) _
                            And (IsNull(dtpDate(i).Value) = False)) = True _
                        Then
                              ok2update = rs_WDS.Fields("Date_TD_Reached") <> dtpDate(i).Value
                        Else
                              ok2update = (IsNull(rs_WDS.Fields("Date_TD_Reached").Value) _
                                And IsNull(dtpDate(i).Value)) = False
                        End If
                        If ok2update Then
                            rs_WDS.Fields("Date_TD_Reached") = dtpDate(i).Value
                        End If
                    End If
                Case 3
                  If ((IsNull(rs_WDS.Fields("Date_Finished")) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("Date_Finished") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("Date_Finished").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                    rs_WDS.Fields("Date_Finished") = dtpDate(i).Value
                  End If
                Case 4
                  If ((IsNull(rs_WDS.Fields("DateOnContract")) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("DateOnContract") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("DateOnContract").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                    rs_WDS.Fields("DateOnContract") = dtpDate(i).Value
                  End If
                Case 5
                  If ((IsNull(rs_WDS.Fields("DateOffContract")) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("DateOffContract") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("DateOffContract").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                    rs_WDS.Fields("DateOffContract") = dtpDate(i).Value
                  End If
               Case 6
                  If ((IsNull(rs_WDS.Fields("Date_off_Location")) = False) _
                    And (IsNull(dtpDate(i).Value) = False)) = True _
                  Then
                    ok2update = rs_WDS.Fields("Date_off_Location") <> dtpDate(i).Value
                  Else
                    ok2update = (IsNull(rs_WDS.Fields("Date_off_Location").Value) _
                      And IsNull(dtpDate(i).Value)) = False
                  End If
                  If ok2update Then
                    rs_WDS.Fields("Date_off_Location") = dtpDate(i).Value
                  End If
                
              End Select
            Next
        
      
        
        

        

        
' update sidetrack main hole record
        Set rs_mainhole = New ADODB.Recordset
        sSql = "SELECT HoleID, WellID, Sidetrack, ParentHoleID, HoleTypeID, " _
        & " WellType, ko_depth, ko_tvd, td_drillermd, td_loggermd, " _
        & " td_drillertvdrt, td_datetime, ko_date, datecreated, lastupdated, " _
        & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Primary_Objective,Secondary_Objective,Seismic_Ref, " _
        & " DateTDReached, Planned_TD_MDRT, Planned_TD_TVDSS, PostDrill_TD_MDRT, PostDrill_TD_TVDSS, " _
        & " PlayType,StatusID, Easting, Northing, PurposeID, Plugback_TD_MD " _
        & " FROM tblSideTrack WHERE HoleID = " & SqlChar(Current.Well.HoleID)


        RWEB_Open
        rs_mainhole.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
        rs_mainhole.Properties("Update Criteria") = adCriteriaKey
        
'        'YFC 20240108 Update Methode GetDisconnectedRecordset
'        Set rs_mainhole = New ADODB.Recordset
'        Set rs_mainhole = GetDisconnectedRecordset(sSql)
'        rs_mainhole.Properties("Update Criteria") = adCriteriaKey
        
        'Update bottom hole location
        
        'Latitude
        If Len(txtGeo(20)) > 0 Then
        
            updateComboListindexByText cboHemiBottom   '//ARS-20111220
        
            If Not IsNull(rs_mainhole.Fields("Lat_Deg")) Then
                If rs_mainhole.Fields("Lat_Deg") <> val(IIf(cboHemiBottom.ListIndex = 1, -txtGeo(20), txtGeo(20))) Then
                    rs_mainhole.Fields("Lat_Deg") = IIf(cboHemiBottom.ListIndex = 1, -txtGeo(20), txtGeo(20))
                End If
            Else
                rs_mainhole.Fields("Lat_Deg") = IIf(cboHemiBottom.ListIndex = 1, -txtGeo(20), txtGeo(20))
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Lat_Deg")) Then
                rs_mainhole.Fields("Lat_Deg") = Null
            End If
        End If
        
        If Len(txtGeo(21)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Lat_Min")) Then
                If rs_mainhole.Fields("Lat_Min") <> val(txtGeo(21)) Then
                    rs_mainhole.Fields("Lat_Min") = txtGeo(21)
                End If
            Else
                rs_mainhole.Fields("Lat_Min") = txtGeo(21)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Lat_Min")) Then
                rs_mainhole.Fields("Lat_Min") = Null
            End If
        End If
        If Len(txtGeo(22)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Lat_Sec")) Then
                If rs_mainhole.Fields("Lat_Sec") <> val(txtGeo(22)) Then
                    rs_mainhole.Fields("Lat_Sec") = txtGeo(22)
                End If
            Else
                rs_mainhole.Fields("Lat_Sec") = txtGeo(22)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Lat_Sec")) Then
                rs_mainhole.Fields("Lat_Sec") = Null
            End If
        End If

        
        'Longitude
        If Len(txtGeo(23)) > 0 Then
        
            updateComboListindexByText cboMeriBottom  '//ARS-20111220
        
            If Not IsNull(rs_mainhole.Fields("Long_Deg")) Then
                If rs_mainhole.Fields("Long_Deg") <> val(IIf(cboMeriBottom.ListIndex = 1, -txtGeo(23), txtGeo(23))) Then
                    rs_mainhole.Fields("Long_Deg") = IIf(cboMeriBottom.ListIndex = 1, -txtGeo(23), txtGeo(23))
                End If
            Else
                rs_mainhole.Fields("Long_Deg") = IIf(cboMeriBottom.ListIndex = 1, -txtGeo(23), txtGeo(23))
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Long_Deg")) Then
                rs_mainhole.Fields("Long_Deg") = Null
            End If
        End If
        
        If Len(txtGeo(24)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Long_Min")) Then
                If rs_mainhole.Fields("Long_Min") <> val(txtGeo(24)) Then
                    rs_mainhole.Fields("Long_Min") = txtGeo(24)
                End If
            Else
                rs_mainhole.Fields("Long_Min") = txtGeo(24)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Long_Min")) Then
                rs_mainhole.Fields("Long_Min") = Null
            End If
        End If
        If Len(txtGeo(25)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Long_Sec")) Then
                If rs_mainhole.Fields("Long_Sec") <> val(txtGeo(25)) Then
                    rs_mainhole.Fields("Long_Sec") = txtGeo(25)
                End If
            Else
                rs_mainhole.Fields("Long_Sec") = txtGeo(25)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Long_Sec")) Then
                rs_mainhole.Fields("Long_Sec") = Null
            End If
        End If

        'Easting / Northing
        If Len(txtGeo(4)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Easting")) Then
                If rs_mainhole.Fields("Easting") <> val(txtGeo(4)) Then
                    rs_mainhole.Fields("Easting") = txtGeo(4)
                End If
            Else
                rs_mainhole.Fields("Easting") = txtGeo(4)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Easting")) Then
                rs_mainhole.Fields("Easting") = Null
            End If
        End If

        If Len(txtGeo(5)) > 0 Then
            If Not IsNull(rs_mainhole.Fields("Northing")) Then
                If rs_mainhole.Fields("Northing") <> val(txtGeo(5)) Then
                    rs_mainhole.Fields("Northing") = txtGeo(5)
                End If
            Else
                rs_mainhole.Fields("Northing") = txtGeo(5)
            End If
        Else
            If Not IsNull(rs_mainhole.Fields("Northing")) Then
                rs_mainhole.Fields("Northing") = Null
            End If
        End If

        UpdateFieldString rs_mainhole.Fields("WellType"), txtWellType.Text

        If lSidetrack <> 0 Then
            UpdateFieldString rs_mainhole.Fields("Seismic_Ref"), txtGeo(6).Text
            UpdateFieldString rs_mainhole.Fields("Primary_Objective"), txtObj(1).Text
            UpdateFieldString rs_mainhole.Fields("Secondary_Objective"), txtObj(2).Text
            UpdateFieldString rs_mainhole.Fields("PlayType"), txtObj(3).Text
            UpdateFieldString rs_mainhole.Fields("StatusID"), dbStatus(0).Columns(0).Value
            UpdateFieldString rs_mainhole.Fields("PurposeID"), dbStatus(1).Columns(0).Value
            
            If ((IsNull(rs_mainhole.Fields("DateTDReached")) = False) And (IsNull(dtpDate(2).Value) = False)) = True Then
                ok2update = rs_mainhole.Fields("DateTDReached") <> dtpDate(2).Value
            Else
                ok2update = (IsNull(rs_mainhole.Fields("DateTDReached").Value) And IsNull(dtpDate(2).Value)) = False
            End If
            If ok2update Then
                rs_mainhole.Fields("DateTDReached") = dtpDate(2).Value
            End If

            If Len(txtObj(4)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("Planned_TD_MDRT")) Then
                    If txtObj(4).Text <> txtObj(4).Tag Then
                        rs_mainhole.Fields("Planned_TD_MDRT") = cu.storeY("tblSidetrack", "Planned_TD_MDRT", txtObj(4))
                    End If
                Else
                    rs_mainhole.Fields("Planned_TD_MDRT") = cu.storeY("tblSidetrack", "Planned_TD_MDRT", txtObj(4))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("Planned_TD_MDRT")) Then
                    rs_mainhole.Fields("Planned_TD_MDRT") = Null
                End If
            End If
                
            If Len(txtObj(5)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("Planned_TD_TVDSS").Value) Then
                    If txtObj(5).Text <> txtObj(5).Tag Then
                        rs_mainhole.Fields("Planned_TD_TVDSS").Value = cu.storeY("tblSidetrack", "Planned_TD_TVDSS", txtObj(5))
                    End If
                Else
                    rs_mainhole.Fields("Planned_TD_TVDSS").Value = cu.storeY("tblSidetrack", "Planned_TD_TVDSS", txtObj(5))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("Planned_TD_TVDSS").Value) Then
                    rs_mainhole.Fields("Planned_TD_TVDSS").Value = Null
                End If
            End If
            
            If Len(txtObj(6)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("Plugback_TD_MD").Value) Then
                    If txtObj(6).Text <> txtObj(6).Tag Then
                        rs_mainhole.Fields("Plugback_TD_MD").Value = cu.storeY("tblSidetrack", "Plugback_TD_MD", txtObj(6))
                    End If
                Else
                    rs_mainhole.Fields("Plugback_TD_MD").Value = cu.storeY("tblSidetrack", "Plugback_TD_MD", txtObj(6))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("Plugback_TD_MD").Value) Then
                    rs_mainhole.Fields("Plugback_TD_MD").Value = Null
                End If
            End If
            
            If Len(txtObj(7)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("PostDrill_TD_MDRT").Value) Then
                    If txtObj(7).Text <> txtObj(7).Tag Then
                        rs_mainhole.Fields("PostDrill_TD_MDRT").Value = cu.storeY("tblSidetrack", "PostDrill_TD_MDRT", txtObj(7))
                    End If
                Else
                    rs_mainhole.Fields("PostDrill_TD_MDRT").Value = cu.storeY("tblSidetrack", "PostDrill_TD_MDRT", txtObj(7))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("PostDrill_TD_MDRT").Value) Then
                    rs_mainhole.Fields("PostDrill_TD_MDRT").Value = Null
                End If
            End If
                
            If Len(txtObj(8)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").Value) Then
                    If txtObj(8).Text <> txtObj(8).Tag Then
                        rs_mainhole.Fields("PostDrill_TD_TVDSS").Value = cu.storeY("tblSidetrack", "PostDrill_TD_TVDSS", txtObj(8))
                    End If
                Else
                    rs_mainhole.Fields("PostDrill_TD_TVDSS").Value = cu.storeY("tblSidetrack", "PostDrill_TD_TVDSS", txtObj(8))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").Value) Then
                    rs_mainhole.Fields("PostDrill_TD_TVDSS").Value = Null
                End If
            End If

        End If
        
        
'       main hole kick-off depth (md = tvd)
'       off shore
        If rs_WDS.Fields("OffShore") Then
          If ((IsNull(rs_WDS.Fields("Water_Depth").Value) = False) _
            And (IsNull(rs_WDS.Fields("Water_Depth").OriginalValue) = False) _
            And (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").Value) = False) _
            And (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue) = False)) _
            = True _
          Then
            ok2update = Abs(rs_WDS.Fields("Water_Depth").Value _
              - rs_WDS.Fields("Water_Depth").OriginalValue) > 0.0001 _
              Or Abs(rs_WDS.Fields("Rig_KB_above_Datum").Value _
              - rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue) > 0.0001
          Else
            ok2update = (IsNull(rs_WDS.Fields("Water_Depth").Value) _
              And IsNull(rs_WDS.Fields("Water_Depth").OriginalValue)) _
              And (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").Value) _
              And IsNull(rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue)) _
              = False
          End If
          If ok2update Then
            rs_mainhole.Fields("ko_depth").Value = _
              rs_WDS.Fields("Water_Depth").Value _
              + rs_WDS.Fields("Rig_KB_above_Datum").Value
            rs_mainhole.Fields("ko_tvd").Value = _
              rs_mainhole.Fields("ko_depth").Value
            mhDataChanged = True
          End If
          
'       on shore
        Else
          If ((IsNull(rs_WDS.Fields("GL_Elevation").Value) = False) _
            And (IsNull(rs_WDS.Fields("GL_Elevation").OriginalValue) = False) _
            And (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").Value) = False) _
            And (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue) = False)) _
            = True _
          Then
            ok2update = Abs(rs_WDS.Fields("GL_Elevation").Value _
            - rs_WDS.Fields("GL_Elevation").OriginalValue) > 0.0001 _
            Or Abs(rs_WDS.Fields("Rig_KB_above_Datum").Value _
            - rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue) > 0.0001
          Else
            ok2update = (IsNull(rs_WDS.Fields("GL_Elevation").Value) _
              And IsNull(rs_WDS.Fields("GL_Elevation").OriginalValue)) _
              And Not (IsNull(rs_WDS.Fields("Rig_KB_above_Datum").Value) _
              And IsNull(rs_WDS.Fields("Rig_KB_above_Datum").OriginalValue)) _
              = False
          End If
          If ok2update Then
            rs_mainhole.Fields("ko_depth").Value = _
              rs_WDS.Fields("GL_Elevation").Value _
              + rs_WDS.Fields("Rig_KB_above_Datum").Value
            rs_mainhole.Fields("ko_tvd").Value = _
              rs_mainhole.Fields("ko_depth").Value
            mhDataChanged = True
          End If
        End If
        
   '    mainhole kick-off date
        If ((IsNull(rs_WDS.Fields("Spud_Date").Value) = False) _
          And (IsNull(rs_WDS.Fields("Spud_Date").OriginalValue) = False)) _
          = True _
        Then
          ok2update = rs_WDS.Fields("Spud_Date").Value _
            <> rs_WDS.Fields("Spud_Date").OriginalValue
        Else
          ok2update = (IsNull(rs_WDS.Fields("Spud_Date").Value) _
            And IsNull(rs_WDS.Fields("Spud_Date").OriginalValue)) _
            = False
        End If
        If ok2update Then
          rs_mainhole.Fields("ko_date").Value = _
            rs_WDS.Fields("Spud_Date").Value
          mhDataChanged = True
        End If
          
   '    mainhole td driller md
        If lSidetrack = 0 Then
            If ((IsNull(rs_WDS.Fields("Post_Drill_TD").Value) = False) _
              And (IsNull(rs_WDS.Fields("Post_Drill_TD").OriginalValue) = False)) _
              = True _
            Then
              ok2update = Abs(rs_WDS.Fields("Post_Drill_TD").Value _
                - rs_WDS.Fields("Post_Drill_TD").OriginalValue) > 0.0001
            Else
              ok2update = (IsNull(rs_WDS.Fields("Post_Drill_TD").Value) _
                And IsNull(rs_WDS.Fields("Post_Drill_TD").OriginalValue)) _
                = False
            End If
            If ok2update Then
              rs_mainhole.Fields("td_drillermd").Value = _
                rs_WDS.Fields("Post_Drill_TD").Value
              mhDataChanged = True
            End If
        Else
            If Len(txtObj(7)) > 0 Then
                If Not IsNull(rs_mainhole.Fields("td_drillermd").Value) Then
                    If txtObj(7).Text <> txtObj(7).Tag Then
                        rs_mainhole.Fields("td_drillermd").Value = cu.storeY("tblSidetrack", "td_drillermd", txtObj(7))
                    End If
                Else
                    rs_mainhole.Fields("td_drillermd").Value = cu.storeY("tblSidetrack", "td_drillermd", txtObj(7))
                End If
            Else
                If Not IsNull(rs_mainhole.Fields("td_drillermd").Value) Then
                    rs_mainhole.Fields("td_drillermd").Value = Null
                End If
            End If
        End If
         
'       mainhole td tvdrt
        If lSidetrack = 0 Then
            If ((IsNull(rs_WDS.Fields("Post_Drill_TVDSS").Value) = False) _
              And (IsNull(rs_WDS.Fields("Post_Drill_TVDSS").OriginalValue) = False) _
              And (IsNull(rs_WDS.Fields("Rig_RT_above_Datum").Value) = False) _
              And (IsNull(rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue) = False)) _
              = True _
            Then
              ok2update = Abs(rs_WDS.Fields("Post_Drill_TVDSS").Value _
                - rs_WDS.Fields("Post_Drill_TVDSS").OriginalValue) > 0.0001 _
              Or Abs(rs_WDS.Fields("Rig_RT_above_Datum").Value _
                - rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue) > 0.0001
            Else
              ok2update = (IsNull(rs_WDS.Fields("Post_Drill_TVDSS").Value) _
                And IsNull(rs_WDS.Fields("Post_Drill_TVDSS").OriginalValue) _
                And IsNull(rs_WDS.Fields("Rig_RT_above_Datum").Value) _
                And IsNull(rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue)) _
                = False
            End If
            If ok2update Then
              rs_mainhole.Fields("td_drillertvdrt").Value = rs_WDS.Fields("Post_Drill_TVDSS").Value + rs_WDS.Fields("Rig_RT_above_Datum").Value
              mhDataChanged = True
            End If
        Else
            If ((IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").Value) = False) _
              And (IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").OriginalValue) = False) _
              And (IsNull(rs_WDS.Fields("Rig_RT_above_Datum").Value) = False) _
              And (IsNull(rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue) = False)) _
              = True _
            Then
              ok2update = Abs(rs_mainhole.Fields("PostDrill_TD_TVDSS").Value _
                - rs_mainhole.Fields("PostDrill_TD_TVDSS").OriginalValue) > 0.0001 _
              Or Abs(rs_WDS.Fields("Rig_RT_above_Datum").Value _
                - rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue) > 0.0001
            Else
              ok2update = (IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").Value) _
                And IsNull(rs_mainhole.Fields("PostDrill_TD_TVDSS").OriginalValue) _
                And IsNull(rs_WDS.Fields("Rig_RT_above_Datum").Value) _
                And IsNull(rs_WDS.Fields("Rig_RT_above_Datum").OriginalValue)) _
                = False
            End If
            If ok2update Then
              rs_mainhole.Fields("td_drillertvdrt").Value = rs_mainhole.Fields("PostDrill_TD_TVDSS").Value + rs_WDS.Fields("Rig_RT_above_Datum").Value
              mhDataChanged = True
            End If
        End If
   '    mainhole TD date
        If lSidetrack = 0 Then
            If ((IsNull(rs_WDS.Fields("Date_TD_Reached").Value) = False) _
              And (IsNull(rs_WDS.Fields("Date_TD_Reached").OriginalValue) = False)) _
              = True _
            Then
              ok2update = rs_WDS.Fields("Date_TD_Reached").Value _
                <> rs_WDS.Fields("Date_TD_Reached").OriginalValue
            Else
              ok2update = (IsNull(rs_WDS.Fields("Date_TD_Reached").Value) _
                And IsNull(rs_WDS.Fields("Date_TD_Reached").OriginalValue)) _
                = False
            End If
            If ok2update Then
              rs_mainhole.Fields("td_datetime").Value = _
                rs_WDS.Fields("Date_TD_Reached").Value
              mhDataChanged = True
            End If
        Else
            If ((IsNull(rs_mainhole.Fields("td_datetime")) = False) And (IsNull(dtpDate(2).Value) = False)) = True Then
                ok2update = rs_mainhole.Fields("td_datetime") <> dtpDate(2).Value
            Else
                ok2update = (IsNull(rs_mainhole.Fields("td_datetime").Value) And IsNull(dtpDate(2).Value)) = False
            End If
            If ok2update Then
                rs_mainhole.Fields("td_datetime") = dtpDate(2).Value
            End If
        End If
        
        'If mhDataChanged Then
          rs_mainhole.Update
          rs_mainhole.UpdateBatch
        'End If
        
        rs_mainhole.Close
        Set rs_mainhole.ActiveConnection = Nothing
        
finish_save:
        rs_WDS.Update
        rs_WDS.ActiveConnection = cnRweb
        rs_WDS.UpdateBatch
        Set rs_WDS.ActiveConnection = Nothing
        RWEB_Close
        
       
        
        
        Current.Well.Name = Trim(txtWell(0).Text)
        
        GetWellElevationCode Current.Well.ID
        
    End If
    
exit_sub:
    If Not (rs_WDS Is Nothing) Then
        Set rs_WDS.ActiveConnection = Nothing
    End If
    RWEB_Close
    Exit Sub
    
err_handler:
    'ThisModule = Me.Name & ".btnOK_Click"
    LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
    Resume exit_sub
Resume
End Sub

'Private Function GetDateTimeOnContract(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As Date
'
'
'   Set rs_Recordset = Nothing
'   sSql = "select top 1 Date_Time_On_Contract from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_On_Contract is null Order By Phase DESC,  Date_Time_On_Contract DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Date_Time_On_Contract"))) Then
''       GetDateTimeOnContract = rs_Recordset.fields("Date_Time_On_Contract").value
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'       GetDateTimeOnContract = rs_Recordset.Fields("Date_Time_On_Contract").Value
'   End If
'End Function
'
'Private Function GetDateTimeOnLocation(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select top 1 Date_Time_On_Location from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_On_Location is null Order By Phase DESC,  Date_Time_On_Location DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Date_Time_On_Location"))) Then
''       GetDateTimeOnLocation = rs_Recordset.fields("Date_Time_On_Location").value  'Format(CDate(rs_Recordset.fields("Date_Time_On_Location").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'       GetDateTimeOnLocation = rs_Recordset.Fields("Date_Time_On_Location").Value  'Format(CDate(rs_Recordset.fields("Date_Time_On_Location").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function
'
'Private Function GetDateTimeRigReleased(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select top 1 Date_Time_Rig_Released from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Date_Time_Rig_Released"))) Then
''       GetDateTimeRigReleased = rs_Recordset.fields("Date_Time_Rig_Released").value 'Format(CDate(rs_Recordset.fields("Date_Time_Rig_Released").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'       GetDateTimeRigReleased = rs_Recordset.Fields("Date_Time_Rig_Released").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Rig_Released").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function
'
'Private Function GetDateTimeOffContract(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select top 1 Date_Time_Off_Contract from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Off_Contract is null Order By Phase DESC,  Date_Time_Off_Contract DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Date_Time_Off_Contract"))) Then
''      GetDateTimeOffContract = rs_Recordset.fields("Date_Time_Off_Contract").value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Contract").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'      GetDateTimeOffContract = rs_Recordset.Fields("Date_Time_Off_Contract").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Contract").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function
'
'Private Function GetDateTimeSpud(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select Top 1 Start_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud = 1 Order By Start_Section_Date DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Start_Section_Date"))) Then
''       GetDateTimeSpud = rs_Recordset.fields("Start_Section_Date").value 'Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'       GetDateTimeSpud = rs_Recordset.Fields("Start_Section_Date").Value 'Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function
'
'Private Function GetDateTimeOffLocation(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select top 1 Date_Time_Off_Location from Drilling_Rig where HoleId = " & SqlGUID(Current.Well.HoleID) & " and not Date_Time_Off_Contract is null Order By Phase DESC,  Date_Time_Off_Contract DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   Dim s As String
''   s = CStr(rs_Recordset.RecordCount)
''   MsgBox (s)
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Date_Time_Off_Location"))) Then
''      GetDateTimeOffLocation = rs_Recordset.fields("Date_Time_Off_Location").value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Location").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'   If (rs_Recordset.RecordCount > 0) Then
'      GetDateTimeOffLocation = rs_Recordset.Fields("Date_Time_Off_Location").Value 'Format(CDate(rs_Recordset.fields("Date_Time_Off_Location").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function
'
'Private Function GetDateTimeTDReached(ByRef pDate As DTPicker) As String
'   Dim sSql As String
'   Dim rs_Recordset As ADODB.Recordset
'   Dim dateResult As String
'
'   Set rs_Recordset = Nothing
'   sSql = "select Top 1 Start_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsTdReached = 1 Order By Start_Section_Date DESC"
'   RWEB_Open
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close
'
''   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset.fields("Start_Section_Date"))) Then
''      GetDateTimeTDReached = rs_Recordset.fields("Start_Section_Date").value ' Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
''   End If
'
'
'   If (rs_Recordset.RecordCount > 0) Then
'      GetDateTimeTDReached = rs_Recordset.Fields("Start_Section_Date").Value ' Format(CDate(rs_Recordset.fields("Start_Section_Date").value), "yyyy-MM-dd hh:mm:ss")
'   End If
'End Function

Private Sub SetDateTimes(first As Integer, Last As Integer)
Dim i As Integer
Dim datetime As Date
  
  On Error GoTo err_handler
  
  For i = first To Last
     If optBatchType(1).Value = True Then
          Select Case i
           Case 0
              dtpDate(i).Value = rs_WDS.Fields("Date_On_Location").Value
           Case 1
               dtpDate(i).Value = rs_WDS.Fields("Spud_Date").Value
           Case 2
               dtpDate(i).Value = rs_WDS.Fields("Date_TD_Reached").Value
           Case 3
               dtpDate(i).Value = rs_WDS.Fields("Date_Finished").Value
           Case 4
               dtpDate(i).Value = rs_WDS.Fields("DateOnContract").Value
           Case 5
               dtpDate(i).Value = rs_WDS.Fields("DateOffContract").Value
           Case 6
               dtpDate(i).Value = rs_WDS.Fields("Date_Off_Location").Value
         End Select
      Else
         Select Case i
           Case 0
'               dateTime = GetDateTimeOnLocation()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeOnLocation()
           Case 1
'               dateTime = GetDateTimeSpud()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeSpud()
           Case 2
'               dateTime = GetDateTimeTDReached()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeTDReached()
           Case 3
'               dateTime = GetDateTimeRigReleased()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeRigReleased()
           Case 4
'               dateTime = GetDateTimeOnContract()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeOnContract()
           Case 5
'               dateTime = GetDateTimeOffContract()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeOffContract()
           Case 6
'               dateTime = GetDateTimeOffLocation()
'               If IsNull(dateTime) Then
'                  dtpDate(i).value = Now
'                  dtpDate(i).CheckBox = False
'               Else
'                  dtpDate(i).value = dateTime
'               End If
               dtpDate(i).Value = Persistence.GetDateTimeOffLocation()
         End Select
          
      End If
      
'Remark YFC 20230125
'    Select Case i
'      Case 0
'         dtpDate(i).value = rs_WDS.fields("Date_On_Location").value
'      Case 1
'          dtpDate(i).value = rs_WDS.fields("Spud_Date").value
'      Case 2
'          dtpDate(i).value = rs_WDS.fields("Date_TD_Reached").value
'      Case 3
'          dtpDate(i).value = rs_WDS.fields("Date_Finished").value
'      Case 4
'          dtpDate(i).value = rs_WDS.fields("DateOnContract").value
'      Case 5
'          dtpDate(i).value = rs_WDS.fields("DateOffContract").value
'    End Select
    
  Next
  

exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".SetDateTimes"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub
  
  
End Sub

'Private Sub SetDateTimes(first As Integer, Last As Integer)
'Dim i As Integer
'Dim sSql As String
'Dim rsDrillingRig As ADODB.Recordset
'
'
'  On Error GoTo err_handler
'  'YFC 20241226
'  'Update Perhitungan Date berdasarkan batch and batch drilling
'
'  If optBatchType(0) = True Then
'      sSql = "Select Top 1 Date_Time_On_Contract, Date_Time_On_Location, Date_Time_Off_Location , Date_Time_Off_Contract, Date_Time_Rig_Released from Drilling_Rig  " _
'               & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " " _
'               & " Order By Rig_RT_Above_Datum desc "
'
''      RWEB_Open
''      Set rsDrillingRig = New ADODB.Recordset
''      rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''      Set rsDrillingRig.ActiveConnection = Nothing
''      RWEB_Close
'
'      'YFC 20240108 Update Methode GetDisconnectedRecordset
'      Set rsDrillingRig = New ADODB.Recordset
'      Set rsDrillingRig = GetDisconnectedRecordset(sSql)
'
'      If rsDrillingRig.RecordCount > 0 Then
'         For i = first To Last
'            Select Case i
'              Case 0
''                 If IsNull(rsDrillingRig.fields("Date_Time_On_Location").value) Then
''                     dtpDate(i).value = DateTime.Now
''                 Else
''                     dtpDate(i).value = rsDrillingRig.fields("Date_Time_On_Location").value
''                 End If
'                 dtpDate(i).value = rsDrillingRig.fields("Date_Time_On_Location").value
''              Case 1
''                  dtpDate(i).value = DateTime.Now
''              Case 2
''                  dtpDate(i).value = DateTime.Now
'               Case 1
'                  Dim rsSpud As New ADODB.Recordset
'                  sSql = "select Start_Section_Date from Drilling_phase where holeid= " & SqlGUID(Current.Well.HoleID) & " and IsSpud = 1"
''                  RWEB_Open
''                  rsSpud.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''                  Set rsSpud.ActiveConnection = Nothing
''                  RWEB_Close
'
'                  'YFC 20240108 Update Methode GetDisconnectedRecordset
'                  Set rsSpud = New ADODB.Recordset
'                  Set rsSpud = GetDisconnectedRecordset(sSql)
'
'                  If rsSpud.RecordCount > 0 Then
'                     If Not IsNull(rsSpud.fields("Start_Section_Date")) Then
'                        dtpDate(i).value = rsSpud.fields("Start_Section_Date").value
'                     End If
'                  End If
'
'                  'dtpDate(i).value = rs_WDS.fields("Spud_Date").value
'               Case 2
'                  Dim rsTdReached As New ADODB.Recordset
'                  sSql = "select Start_Section_Date from Drilling_phase where holeid= " & SqlGUID(Current.Well.HoleID) & " and IsTdReached = 1"
''                  RWEB_Open
''                  rsTdReached.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''                  Set rsTdReached.ActiveConnection = Nothing
''                  RWEB_Close
'
'                  'YFC 20240108 Update Methode GetDisconnectedRecordset
'                  Set rsTdReached = New ADODB.Recordset
'                  Set rsTdReached = GetDisconnectedRecordset(sSql)
'
'                  If rsTdReached.RecordCount > 0 Then
'                     If Not IsNull(rsTdReached.fields("Start_Section_Date")) Then
'                        dtpDate(i).value = rsTdReached.fields("Start_Section_Date").value
'                     End If
'                  End If
'
'                  'dtpDate(i).value = rs_WDS.fields("Date_TD_Reached").value
'              Case 3
''                 If IsNull(rsDrillingRig.fields("Date_Time_Rig_Released").value) Then
''                     dtpDate(i).value = DateTime.Now
''                 Else
''                     dtpDate(i).value = rsDrillingRig.fields("Date_Time_Rig_Released").value
''                 End If
'                 dtpDate(i).value = rsDrillingRig.fields("Date_Time_Rig_Released").value
'              Case 4
''                 If IsNull(rsDrillingRig.fields("Date_Time_On_Contract").value) Then
''                     dtpDate(i).value = DateTime.Now
''                 Else
''                     dtpDate(i).value = rsDrillingRig.fields("Date_Time_On_Contract").value
''                 End If
'                 dtpDate(i).value = rsDrillingRig.fields("Date_Time_On_Contract").value
'              Case 5
''                 If IsNull(rsDrillingRig.fields("Date_Time_Off_Contract").value) Then
''                     dtpDate(i).value = DateTime.Now
''                 Else
''                     dtpDate(i).value = rsDrillingRig.fields("Date_Time_Off_Contract").value
''                 End If
'                 dtpDate(i).value = rsDrillingRig.fields("Date_Time_Off_Contract").value
'              Case 6
''                 If IsNull(rsDrillingRig.fields("Date_Time_Off_Location").value) Then
''                     dtpDate(i).value = DateTime.Now
''                 Else
''                     dtpDate(i).value = rsDrillingRig.fields("Date_Time_Off_Location").value
''                 End If
'                 dtpDate(i).value = rsDrillingRig.fields("Date_Time_Off_Location").value
'            End Select
'         Next
''      Else
''         For i = first To Last
''            Select Case i
''              Case 0
''                 dtpDate(i).value = DateTime.Now
''              Case 1
''                  dtpDate(i).value = DateTime.Now
''              Case 2
''                  dtpDate(i).value = DateTime.Now
''              Case 3
''                  dtpDate(i).value = DateTime.Now
''              Case 4
''                  dtpDate(i).value = DateTime.Now
''              Case 5
''                  dtpDate(i).value = DateTime.Now
''              Case 6
''                  dtpDate(i).value = DateTime.Now
''            End Select
''         Next
'      End If
'
'  Else
'      For i = first To Last
'         Select Case i
'           Case 0
'              dtpDate(i).value = rs_WDS.fields("Date_On_Location").value
'           Case 1
'               dtpDate(i).value = rs_WDS.fields("Spud_Date").value
'           Case 2
'               dtpDate(i).value = rs_WDS.fields("Date_TD_Reached").value
'           Case 3
'               dtpDate(i).value = rs_WDS.fields("Date_Finished").value
'           Case 4
'               dtpDate(i).value = rs_WDS.fields("DateOnContract").value
'           Case 5
'               dtpDate(i).value = rs_WDS.fields("DateOffContract").value
'           Case 6
'               dtpDate(i).value = rs_WDS.fields("Date_Off_Location").value
'         End Select
'      Next
'  End If
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    ThisModule = Me.Name & ".SetDateTimes"
'    LogError Err.Number, Err.Description, ThisModule
'    Resume Next 'exit_sub
'
'
'End Sub



Private Function ValidateTabs() As Boolean

    Dim bError As Boolean
    
    On Error GoTo err_handler

  ' Check each tab (in turn) for
  ' validation errors.  The tab index is passed
  ' to each function so the tab can be made current
    bError = ValidateWellTab(0)
    If Not (bError) Then
        bError = ValidateGeoTab(1)
    End If
    If Not (bError) Then
        bError = ValidateObjTab(2)
    End If
    
  ' ValidateGeoSumTab
  ' ValidateDrillSumTab
    
    ValidateTabs = bError
    
      
exit_function:
    Exit Function
    
    
err_handler:
    ThisModule = Me.Name & ".ValidateTabs"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function
    
End Function


Private Sub btnCancel_Click()
Dim sMsg As String
Dim iReturn As Integer
    
   
    On Error Resume Next
    dbService.Visible = False
    ' Cancelling this screen is only possible if this well
    'has just been added.  Prompt before discarding this info
    If bWriteOK Then
      sMsg = "Any changes made will be lost" & vbCrLf & "Proceed?"
      iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
      If (iReturn = vbYes) Then
        Retval = Cancel
        EditWell_Result = Cancel
 '      Hide
        Unload Me
      End If
    Else
      Retval = Cancel
      Unload Me
    End If
End Sub


Private Sub btnCasings_Click()
    dbService.Visible = False
    ShowStatus ("Loading casing for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    SaveGeo
    Load frmCasing
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmCasing.Show vbModal
End Sub


Private Sub btnContractors_Click()
    
    On Error Resume Next
    dbService.Visible = False
  ' Create the recordset of contractor info
  ' relevant to this well
    ShowStatus ("Loading contractors for " & Trim(Current.Well.Name) & "...")
    SaveGeo
    Screen.MousePointer = vbHourglass
    Load frmContractors
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    
    frmContractors.Show vbModal, Me
End Sub


Private Sub btnFormation_Click()
    dbService.Visible = False
    ShowStatus ("Loading Formation Tops for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    SaveGeo
    Load frmFormation
    frmFormation.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmFormation.Show vbModal
End Sub


Private Sub btnInterests_Click()
    dbService.Visible = False
    ShowStatus ("Loading Interests for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    SaveGeo
    Load frmPartner
    frmPartner.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmPartner.Show vbModal
End Sub


Private Sub btnPlugs_GotFocus()
'  cboSpheroid.Width = 3285
End Sub


Private Sub btnTargets_Click()
    dbService.Visible = False
    ShowStatus ("Loading Targets for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    SaveGeo
    Load frmTarget
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmTarget.Show vbModal
End Sub


Private Sub UpdateFieldString(fld As ADODB.Field, newValue)
    If Trim$(newValue) <> "" Then
        If Not IsNull(fld.Value) Then
            If fld.Value <> Trim$(newValue) Then
                fld.Value = Trim$(newValue)
            End If
        Else
            fld.Value = Trim$(newValue)
        End If
    Else
        If Not IsNull(fld.Value) Then
            fld.Value = Null
        End If
    End If
End Sub


Private Sub btnOK_Click()

    'Validasi jika mau ubah menjadi non batch drilling
    Dim result As String
    result = validateBatchDrilling
    If result <> "" Then
      MsgBox result, vbInformation
      Exit Sub
    End If
    
    dbService.Visible = False
    If bWriteOK Then
        SaveGeo
    End If
       
   If Not ValidError Then
    Unload Me
   Else
      ValidError = False
   End If
    
    
End Sub


Private Sub btnPlugs_Click()
    dbService.Visible = False
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Plugs for " & Trim(Current.Well.Name) & "...")
    SaveGeo
    Load frmPlug
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmPlug.Show vbModal
End Sub


Private Sub cboHemi_Change()
  Dim ch As String
  
  If Len(cboHemi) > 0 Then
    ch = UCase(cboHemi)
    If Not IsNull(cboHemi) And ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      cboHemi.SetFocus
    Else
      cboHemi = ch
      
      
      
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cboHemi_Click()
  dbService.Visible = False
  CheckGeo
End Sub

Private Sub cboHemi_Validate(Cancel As Boolean)
  Dim ch As String
  
  If Len(Trim(cboHemi)) > 0 Then
    ch = UCase(cboHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      Cancel = True
    Else
      cboHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

'//ARS-20111220
Private Sub updateComboListindexByText(cbo As ComboBox)
Dim intIndex As Integer
Dim i As Integer

    intIndex = -1   'value is not in list
    For i = 0 To cbo.ListCount - 1
        If UCase(cbo.Text) = UCase(cbo.List(i)) Then
            intIndex = i
            Exit For
        End If
    Next
    cbo.ListIndex = intIndex
    
End Sub

Private Sub cboHemiBottom_Change()
Dim ch As String
  
  If Len(cboHemiBottom) > 0 Then
    ch = UCase(cboHemiBottom)
    If Not IsNull(cboHemiBottom) And ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      cboHemiBottom.SetFocus
    Else
      cboHemiBottom = ch
      
      
      'CheckGeo
    End If
  Else
    'CheckGeo
  End If
End Sub


Private Sub cboHemiBottom_Click()
  dbService.Visible = False
  CheckGeo
End Sub


Private Sub cboHemiBottom_Validate(Cancel As Boolean)
  Dim ch As String
  
  If Len(Trim(cboHemiBottom)) > 0 Then
    ch = UCase(cboHemiBottom)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      Cancel = True
    Else
      cboHemiBottom = ch
      'CheckGeo
    End If
  Else
    'CheckGeo
  End If
End Sub


Private Sub cboMeri_Change()
  Dim ch As String
  
  dbService.Visible = False
  
  If Len(Trim(cboMeri)) > 0 Then
    ch = UCase(cboMeri)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      cboMeri.SetFocus
    Else
      cboMeri = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cboMeri_Click()
  CheckGeo
End Sub

Private Sub cboMeri_Validate(Cancel As Boolean)
  Dim ch As String
  
  If Len(Trim(cboMeri)) > 0 Then
    ch = UCase(cboMeri)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      Cancel = True
    Else
      cboMeri = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub



Private Sub cboMeriBottom_Change()
Dim ch As String
  
  dbService.Visible = False
  
  If Len(Trim(cboMeriBottom)) > 0 Then
    ch = UCase(cboMeriBottom)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      cboMeriBottom.SetFocus
    Else
      cboMeriBottom = ch
      'CheckGeo
    End If
  Else
    'CheckGeo
  End If
End Sub


Private Sub cboMeriBottom_Click()
  CheckGeo
End Sub


Private Sub cboMeriBottom_Validate(Cancel As Boolean)
Dim ch As String
  
  If Len(Trim(cboMeriBottom)) > 0 Then
    ch = UCase(cboMeriBottom)
    If ch <> "E" And ch <> "W" Then
      MsgBox "Expected E or W"
      Cancel = True
    Else
      cboMeriBottom = ch
      'CheckGeo
    End If
  Else
    'CheckGeo
  End If
End Sub


Private Sub cboNHemi_Change()
  Dim ch As String
  
  If Len(Trim(cboNHemi)) > 0 Then
    ch = UCase(cboNHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      cboNHemi.SetFocus
    Else
      cboNHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cboNHemi_Click()
  dbService.Visible = False
  CheckGeo
End Sub

Private Sub cboNHemi_Validate(Cancel As Boolean)
  Dim ch As String
  
  If Len(Trim(cboNHemi)) > 0 Then
    ch = UCase(cboNHemi)
    If ch <> "N" And ch <> "S" Then
      MsgBox "Expected N or S"
      Cancel = True
    Else
      cboNHemi = ch
      CheckGeo
    End If
  Else
    CheckGeo
  End If
End Sub

Private Sub cmdDateandCost_Click()
   Dim sErrTrackingMsg As String
   Dim strConnectionString As String
   Dim intUserSet As Integer
   Dim strUnitSystem As String
   Dim strHoleId As String
   Dim strDatasource As String
   Dim strLicenseFolder As String
   Dim strRWebFolder As String
   Dim sErrMsg As String
   Dim res As Long
   
   On Error GoTo EditWellError

            sErrTrackingMsg = "Check if Well Data module loaded"
            If modProcessAPI.IsProcessRunning("rweb_editwell.exe") Then
               MsgBox "Well Data module is already loaded.", vbOKOnly + vbExclamation
               Exit Sub
            End If

            'check if Geomin executable file exist?
            Dim strWellDataPath As String
            strWellDataPath = App.Path & "\EditWell\"
            If Dir(strWellDataPath & "RWeb_EditWell.Exe", vbNormal) = "" Then
               MsgBox "Well Data executable file is not found."
               Exit Sub

            End If

            Screen.MousePointer = vbDefault

            'get all parameters needed from RWeb setting to be passed into Geomin application.
            sErrTrackingMsg = "getParameterFromSettings"
            getParameterFromSettings strConnectionString, intUserSet, _
                  strUnitSystem, strHoleId, strDatasource, _
                  strRWebFolder, strLicenseFolder

            Dim strExecuteEditWell As String
            Dim strExecuteEditWellParam As String

            'construct command parameter for shell excute
            sErrTrackingMsg = "construct command parameter for shell excute"
            strExecuteEditWell = strWellDataPath & "RWeb_EditWell.EXE"

            strExecuteEditWellParam = "ConnectionString=""" & strConnectionString & """"
            strExecuteEditWellParam = strExecuteEditWellParam & " UserID=" & gUserID
            strExecuteEditWellParam = strExecuteEditWellParam & " HoleId=" & strHoleId
            strExecuteEditWellParam = strExecuteEditWellParam & " UnitSystem=" & strUnitSystem
            strExecuteEditWellParam = strExecuteEditWellParam & " UserSet=" & intUserSet
            strExecuteEditWellParam = strExecuteEditWellParam & " Dataset=" & strDatasource
            strExecuteEditWellParam = strExecuteEditWellParam & " RWebFolder=""" & strRWebFolder & """"
            strExecuteEditWellParam = strExecuteEditWellParam & " LicenseFolder=""" & strLicenseFolder & """"
            
            sErrTrackingMsg = "shell execute"
               res = ShellExecute(0&, "open", strExecuteEditWell, strExecuteEditWellParam, strWellDataPath, vbNormalFocus)
               
EditWellError:
            Screen.MousePointer = vbDefault
            If Err.Number <> 0 Then

                sErrMsg = "Error loading Date and Cost (Well Data) module: " & vbNewLine & _
                "Module is not available or not installed correctly" & _
                vbNewLine & "[" & Err.Description & "]"

                MsgBox sErrMsg, vbCritical

                LogError Err.Number, Err.Description, Me.Name & ".tbrMain_ButtonClick"
                LogError Err.Number, "Tracking: " & sErrTrackingMsg, Me.Name & ".tbrMain_ButtonClick"

                Err.Clear
            End If
End Sub

Private Sub getParameterFromSettings(ByRef pConnectionString As String, _
   ByRef pUserSet As Integer, ByRef pUnitSystem As String, _
   ByRef pHoleId As String, ByRef pDataSource As String, _
   Optional ByRef pRWebFolder As String = "", _
   Optional ByRef pLicenseFolder As String = "")

   modSettingsFile.OpenSettingsRS
            
   'Get connection string
   pConnectionString = modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Connection String", "")
   
   'Get User set id
   pUserSet = CInt(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UserSet", 1))
   
   'Get unit system
   pUnitSystem = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UnitsOfMeasure"))
   
   'Get selected hole
   pHoleId = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Current Hole"))
   
   'Get Datasource
   pDataSource = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Datasource"))
   
   
   'lines below for module that using modular rweb license
   'eq: FTiR
   
   'Get RWeb folder
   pRWebFolder = App.Path
   
   'Get current license folder
   pLicenseFolder = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "LicenseServer"))
   
   
   modSettingsFile.CloseSettingsRS
            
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
'   frm.LinkModule = MainWell
   Discussions MainWell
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
    Dim frm As frmDocLinks
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Linked Documents Form...")
    
    Set frm = New frmDocLinks
    frm.Well = Current.Well.ID
    frm.Hole = Current.Well.HoleID
    
    frm.Show vbModal, Me

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdDocs_Click"
    Resume exit_sub
End Sub

Private Sub cmdGeo2Utm_Click()

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

  On Error GoTo err_handler
  
  dbService.Visible = False

  lat_deg = txtGeo(0)
  lat_min = txtGeo(15)
  lat_sec = txtGeo(17)

  long_deg = txtGeo(1)
  long_min = txtGeo(14)
  long_sec = txtGeo(16)

  'SemiMajor_Axis = cboSpheroid.Column(2)
  'SemiMinor_Axis = cboSpheroid.Column(3)
  SemiMajor_Axis = tdbgEllipsoid.Columns(2).Value
  SemiMinor_Axis = tdbgEllipsoid.Columns(3).Value
  
  'If cboHemi = "S" Then
   If cboHemi.ListIndex = 1 Then ' = "S" Then
      lat_deg = -lat_deg
      cboNHemi.ListIndex = 1
   Else
      cboNHemi.ListIndex = 0
   End If
  
   'If cboMeri = "W" Then
   If cboMeri.ListIndex = 1 Then ' "W" Then
      long_deg = -long_deg
   End If

  geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
    Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 1
  
  txtGeo(2) = Format(Easting, "#.000")
  txtGeo(3) = Format(Northing, "#.000")
  txtGeo(12) = zone
  
  CheckGeo


exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdGeo2Utm_Click"
  Resume exit_sub
  

End Sub

Private Sub cmdLessons_Click()
    'Lessons Learnt Code
    Dim frm As frmLessonsLearned
    
    On Error GoTo err_handler
  
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Lessons Learned...")

    Set frm = New frmLessonsLearned
    frm.Well = Current.Well.ID
    frm.Hole = Current.Well.HoleID
    
    'Use default source id and name (well id and well table name)
        
    frm.Show vbModal, Me

exit_sub:
    Set frm = Nothing
    
    Screen.MousePointer = vbDefault
    ShowStatus ("Ready")
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
    Resume exit_sub
End Sub

Private Sub cmdPersonnel_Click()
    dbService.Visible = False
    On Error Resume Next
    ShowStatus ("Loading Personnel form for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    SaveGeo
    Load frmPOBList
    frmPOBList.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmPOBList.Show vbModal
   
End Sub

Private Sub cmdPlatforms_Click()
    
    'Show platform edit form
    mdiGeois.mnuEditPlatform_Click

    'Get platform slot data
    Dim strSlotId As String
    strSlotId = Trim$(txtWell(10).Tag)

    'Refresh UI
    If strSlotId <> "" Then
        db_Load_Slot strSlotId, PlatformSlot_2
    End If
    
End Sub

Private Sub cmdPlatformSlot_Click()
'Dim lrs_Recordset As ADODB.Recordset
Dim ls_PlatformSlot As String
Dim frm_PlatformSlots As frmPlatformSlots

   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Platform...")

   Set frm_PlatformSlots = New frmPlatformSlots

   With frm_PlatformSlots
      If .InitForm(txtWell(10).Tag) = True Then
         .ProjectID = sSelectedProject
         .Show vbModal, Me
         If Not (.SelectedNode Is Nothing) Then
            'ls_PlatformSlot = .SelectedNode.parent & " / " & .SelectedNode.Text
            'txtWell(10).Text = ls_PlatformSlot
            'txtWell(10).Tag = .SelectedNode.Key
            db_Load_Slot .SelectedNode.Key, PlatformSlot_2
            bWellLinkedToSlot = True
         Else
            txtWell(10).Text = ""
            txtWell(10).Tag = ""
            
            bWellLinkedToSlot = False
         End If
      End If
   End With
    
   EnableSlotControls
    
exit_sub:
   ReleaseObject frm_PlatformSlots
   Screen.MousePointer = vbDefault
   ShowStatus ("")
   Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".cmdPlatformSlot_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub

End Sub

Private Sub cmdShowService_Click()
    'If Not dbService.Enabled = False Then
    '    Exit Sub
    'End If
    If dbService.Visible Then
      dbService.Visible = False
    Else
      dbService.Left = txtService.Left + Frame4.Left + tabwell.Left  '+ Screen.TwipsPerPixelX
      dbService.Top = txtService.Top + txtService.Height + Frame4.Top + tabwell.Top
      
      dbService.Visible = True
      dbService.Enabled = True
      dbService.ZOrder
      'On Error Resume Next
      dbService.SetFocus
    End If
End Sub





Private Sub cmdSideTrack_Click()
Dim rs As ADODB.Recordset
Dim sSql As String
   
   dbService.Visible = False
   ShowStatus ("Loading SideTracks for " & Trim(Current.Well.Name) & "...")
   Screen.MousePointer = vbHourglass
   SaveGeo
   Load frmSideTrack
   Screen.MousePointer = vbNormal
   frmSideTrack.Show vbModal
    
   Set rs = New ADODB.Recordset
   sSql = "SELECT ParentHoleID,Sidetrack,WellType " _
       & " FROM tblSideTrack WHERE HoleID = " & SqlChar(Current.Well.HoleID)
'   RWEB_Open
'   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
   
   'YFC 20240108 Update Methode GetDisconnectedRecordset
   Set rs = New ADODB.Recordset
   Set rs = GetDisconnectedRecordset(sSql)
                  
   If Not IsNull(rs.Fields("WellType").Value) Then
       txtWellType.Text = rs.Fields("WellType").Value
   Else
       txtWellType.Text = ""
   End If
    
   If mdiGeois.tbrMain.Buttons("btnOpenWell").Value = tbrPressed Then
        If bWriteOK Then
            frmSelectWell.ReLoad
        End If
   Else
      ShowWellPanel
   End If

exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
   ThisModule = Me.Name & ".cmdSideTrack_Click"
   LogError Err.Number, Err.Description, ThisModule
   Resume Next 'exit_sub

End Sub


Private Sub cmdUtm2Geo_Click()

Dim lat_deg As Integer
Dim lat_min As Integer
Dim lat_sec As Double
Dim long_deg As Integer
Dim long_min As Integer
Dim long_sec As Double
Dim Easting As Double
Dim Northing As Double
Dim zone As Integer
Dim majorsemi_axis As Double
Dim minorsemi_axis As Double
Dim conversion_type As Integer

Dim SemiMajor_Axis As Double
Dim SemiMinor_Axis As Double

  On Error GoTo err_handler
  dbService.Visible = False
  
  Easting = txtGeo(2)
  Northing = txtGeo(3)
  zone = txtGeo(12)
  
   'If cboNHemi = "S" Then
   If cboNHemi.ListIndex = 1 Then '"S" Then
      Northing = -Northing
   End If

  'SemiMajor_Axis = cboSpheroid.Column(2)
  'SemiMinor_Axis = cboSpheroid.Column(3)
  'SemiMajor_Axis = dbSpheroid.Columns(2).Value
  'SemiMinor_Axis = dbSpheroid.Columns(3).Value
  SemiMajor_Axis = tdbgEllipsoid.Columns(2).Value
  SemiMinor_Axis = tdbgEllipsoid.Columns(3).Value
  
  
  geo2utm lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, _
    Easting, Northing, zone, SemiMajor_Axis, SemiMinor_Axis, 2
  
  txtGeo(0) = Abs(lat_deg)
  txtGeo(15) = Abs(lat_min)
  txtGeo(17) = Format(Abs(lat_sec), "#.00000")

  txtGeo(1) = Abs(long_deg)
  txtGeo(14) = Abs(long_min)
  txtGeo(16) = Format(Abs(long_sec), "#.00000")
  
   If lat_deg < 0 Then
      cboHemi.ListIndex = 1 'cboHemi = "S"
   Else
      cboHemi.ListIndex = 0 'cboHemi = "N"
   End If
  
   If long_deg < 0 Then
      cboMeri.ListIndex = 1 'cboMeri = "W"
   Else
      cboMeri.ListIndex = 0 'cboMeri = "E"
   End If
  
  CheckGeo
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdUtm2Geo_Click"
  Resume exit_sub
   
End Sub










Private Sub dbElevationType_Click()
    dbService.Visible = False
End Sub

Private Sub dbProjects_Validate(Cancel As Boolean)
   If (Trim(txtWell(10).Text) <> "") Then
      If dbProjects.Columns(0).Value <> sSelectedProject Then
         If MsgBox("Changing project will remove assigned Platform and Slot. Continue?", vbYesNo + vbQuestion) = vbNo Then
            dbProjects.Columns(0).Value = sSelectedProject
            dbProjects.Columns(0).Refetch
            Exit Sub
         End If
         
         txtWell(10).Text = ""
         txtWell(10).Tag = ""
         bWellLinkedToSlot = False
      End If
   End If
   sSelectedProject = dbProjects.Columns(0).Value
End Sub

Private Sub dbService_LostFocus()
'  dbService.Visible = False
End Sub

Private Sub dbService_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If (Not bWriteOK) Then Exit Sub
    
    txtService.Text = dbService.Columns(1) '2)
    'sServiceCompany = dbService.Columns(0)
    If Not bKeepOpenService Then
        txtService.SetFocus
        dbService.Visible = False
    Else
        bKeepOpenService = False
    End If
End Sub


Private Sub dbService_SelChange(Cancel As Integer)
    dbService.SetFocus
End Sub


Private Sub dtpDate_Change(index As Integer)
Dim sDateDiff As String
Dim dDateDiff As Double

   'YFC 20241226 Perhitungan location days yaitu date on location - date off location
    Select Case index
       Case 0, 1, 3, 6
       If IsDate(dtpDate(0)) And IsDate(dtpDate(6)) Then
            'sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).Value, dtpDate(6).Value) / 24), "##,##0.00")
            'sDateDiff = Format(Str$(DateDiff("s", dtpDate(0).Value, dtpDate(6).Value) / 3600), "##,##0.00")
            txtTotalDaysOnLocation.Text = CalculateDateDiff(dtpDate(0).Value, dtpDate(6).Value)  ' sDateDiff
        Else
          If IsDate(dtpDate(0)) Then
            'sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).Value, Now()) / 24), "##,##0.00")
            'sDateDiff = Format(Str$(DateDiff("s", dtpDate(0).Value, Now()) / 3600), "##,##0.00")
            txtTotalDaysOnLocation.Text = CalculateDateDiff(dtpDate(0).Value, Now()) ' sDateDiff
          Else
            txtTotalDaysOnLocation.Text = ""
          End If
       End If
       If IsDate(dtpDate(1)) And IsDate(dtpDate(3)) Then
           'sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).Value, dtpDate(3).Value) / 24), "##,##0.00")
           'sDateDiff = Format(Str$(DateDiff("s", dtpDate(1).Value, dtpDate(3).Value) / 3600), "##,##0.00")
           
           txtDaysFromSpud.Text = CalculateDateDiff(dtpDate(1).Value, dtpDate(3).Value) ' sDateDiff
       Else
          If IsDate(dtpDate(1)) Then
            'sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).Value, Now()) / 24), "##,##0.00")
            'sDateDiff = Format(Str$(DateDiff("s", dtpDate(1).Value, Now()) / 3600), "##,##0.00")
            txtDaysFromSpud.Text = CalculateDateDiff(dtpDate(1).Value, Now()) ' sDateDiff
          Else
            txtDaysFromSpud.Text = ""
          End If
       End If
       Case 4, 5
       If IsDate(dtpDate(4)) And IsDate(dtpDate(5)) Then
            'sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).Value, dtpDate(5).Value) / 24), "##,##0.00")
            'sDateDiff = Format(Str$(DateDiff("s", dtpDate(4).Value, dtpDate(5).Value) / 3600), "##,##0.00")
            txtDaysOnContract.Text = CalculateDateDiff(dtpDate(4).Value, dtpDate(5).Value) ' sDateDiff
        Else
          If IsDate(dtpDate(4)) Then
            'sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).Value, Now()) / 24), "##,##0.00")
            'sDateDiff = Format(Str$(DateDiff("s", dtpDate(4).Value, Now()) / 3600), "##,##0.00")
            txtDaysOnContract.Text = CalculateDateDiff(dtpDate(4).Value, Now())  'sDateDiff
          Else
            txtDaysOnContract.Text = ""
          End If
       End If
    End Select
End Sub


Private Sub dtpDate_Validate(index As Integer, Cancel As Boolean)
Dim sDateDiff As String
Dim dDateDiff As Double
   'YFC 20241226 Update perhitungan date on location dikurangi date off location
   If IsDate(dtpDate(0)) And IsDate(dtpDate(6)) Then
           
      'sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).Value, dtpDate(6).Value) / 24), "##,##0.00")
      txtTotalDaysOnLocation.Text = CalculateDateDiff(dtpDate(0).Value, dtpDate(6).Value)  ' sDateDiff
   End If
End Sub


Private Sub Form_Click()
  dbService.Visible = False
End Sub

Private Sub Form_Initialize()
   NewWell = False
   
   
   
End Sub

Private Sub Form_Load()
  
   
  Dim i As Integer, N As Integer
  Dim lBackColour As Long
  
  
   FontFormControls Me
   
   'tlbGeoSummary.Buttons("btnRefresh").Enabled = True
  
   On Error Resume Next
   tbrInterpolatePlannedTD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolatePlannedTD.Buttons(1).Image = 1
   'tbrInterpolatePlannedTD.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   tbrInterpolatePostDrillTD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolatePostDrillTD.Buttons(1).Image = 1
   'tbrInterpolatePostDrillTD.DisabledImageList = mdiGeois.imlInterpolateDisabled
   
   'ARS-20120828
   tbrInterpolateLoggerTD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateLoggerTD.Buttons(1).Image = 1
   
  On Error GoTo err_handler
  
'   initialize units conversion
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    ValidError = False
    
    For i = 0 To 6
      dtpDate(i).CustomFormat = "dd-MMM-yyyy HH:mm" ' tt"
      dtpDate(i).Format = dtpCustom
    Next
    
'   set up data
    Initialise
    
    rtfGeoSummary_Click
        ' Configure dlgOpenFile for opening and
    ' saving files.
    With dlgCommon
        .DefaultExt = ".rtf"
        .Filter = "RTF file (*.RTF) | *.RTF"
    End With
    'Centre Me
    Screen.MousePointer = vbDefault
    
    
' setup read/write restrictions:-
    lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
    
'    mdiGeois.rsWell.Filter = "Hole_ID=" & SqlChar(HoleId)
'    If mdiGeois.rsWell.Fields("Type").Value = 0 Then
'      txtWellType.Locked = Not bWriteOK
'      txtWellType.BackColor = lBackColour
'    End If
'    mdiGeois.rsWell.Filter = ""
    
'    For i = 0 To 9
'        txtWell(i).Locked = (Not bWriteOK)
'        txtWell(i).BackColor = lBackColour
'    Next
    
    'ARS-20120627 Lock Basin and Permit textbox
    For i = 0 To 12
        If i <> 10 Then
            txtWell(i).Locked = (Not bWriteOK)
            txtWell(i).BackColor = lBackColour
        End If
    Next
    
    'txtCostCode.Locked = (Not bWriteOK)
    'txtCostCode.BackColor = lBackColour
    
    For i = 0 To 17
      'If i <> 4 And i <> 5 Then
      If i = 8 And i = 9 And i = 13 Then
        txtGeo(i).Locked = (Not bWriteOK)
        txtGeo(i).BackColor = lBackColour
      End If
    Next
    
    
    'Bottom Hole Location
    For i = 20 To 25
      'If i <> 4 And i <> 5 Then
        txtGeo(i).Locked = (Not bWriteOK)
        txtGeo(i).BackColor = lBackColour
      'End If
    Next
    
    
    For i = 0 To 1
        dbStatus(i).Enabled = bWriteOK
        dbStatus(i).BackColor = lBackColour
    Next
    For i = 1 To 8
        txtObj(i).Locked = (Not bWriteOK)
        txtObj(i).BackColor = lBackColour
    Next
    
    tbrInterpolatePlannedTD.Buttons(1).Enabled = bWriteOK     'links with txtObj(5)
    tbrInterpolatePostDrillTD.Buttons(1).Enabled = bWriteOK   'links with txtObj(8)
    
    cmdPlatformSlot.Enabled = bWriteOK
    
'    mskAFE_Amount.Enabled = bWriteOK
'    mskAFE_Amount.BackColor = lBackColour
'
'    txtAFE_Amount.Locked = (Not bWriteOK)
'    txtAFE_Amount.BackColor = lBackColour
'    txtAFE_Amount.ZOrder
    
    cmdGeo2Utm.Enabled = bWriteOK And Current.Project.UTMZone
    cmdUtm2Geo.Enabled = bWriteOK And Current.Project.UTMZone
    dbCountry.Enabled = bWriteOK
    dbCountry.BackColor = lBackColour
    tdbgEllipsoid.Enabled = bWriteOK
    tdbgEllipsoid.BackColor = lBackColour
    
    cboHemi.Enabled = bWriteOK
    cboHemi.BackColor = lBackColour
    
    cboMeri.Enabled = bWriteOK
    cboMeri.BackColor = lBackColour
    
    cboNHemi.Enabled = bWriteOK
    cboNHemi.BackColor = lBackColour
    
    cboHemiBottom.Enabled = bWriteOK
    cboHemiBottom.BackColor = lBackColour
    
    cboMeriBottom.Enabled = bWriteOK
    cboMeriBottom.BackColor = lBackColour
    
    'wyn 29/04/2003
    dbProjects.Enabled = bWriteOK
    dbProjects.BackColor = lBackColour
    
    For i = 0 To 1
        optOffShore(i).Enabled = bWriteOK
    Next
    dbElevationType.Enabled = bWriteOK
    dbElevationType.BackColor = lBackColour
    
'    txtService.Locked = (Not bWriteOK)
'    txtService.BackColor = lBackColour
'    cmdShowService.Enabled = bWriteOK
    
  ' chkExp.Enabled = bWriteOK
  ' chkDev.Enabled = bWriteOK
  ' chkApp.Enabled = bWriteOK
    rtfGeoSummary.Locked = (Not bWriteOK)
    rtfGeoSummary.BackColor = lBackColour
    rtfDrilling.Locked = (Not bWriteOK)
    rtfDrilling.BackColor = lBackColour
    
'    'YFC 20241227 Disabled
'    For i = 0 To 6
'      dtpDate(i).Enabled = Not bWriteOK
'      'dtpDate(i).CalendarBackColor = lBackColour
'    Next
    
'    For i = 0 To 6
'      dtpDate(i).Enabled = bWriteOK
'      dtpDate(i).CalendarBackColor = lBackColour
'    Next
    
    With rtfGeoSummary
        .Top = tabwell.TabHeight + (Screen.TwipsPerPixelY * 6)
        .Left = (Screen.TwipsPerPixelX * 6)
        .Width = tabwell.Width - .Left - (Screen.TwipsPerPixelX * 6)
        .Height = tabwell.Height - .Top - (Screen.TwipsPerPixelY * 6)
        
        rtfDrilling.Move .Left, .Top, .Width, .Height
    End With

    tabwell.Tab = 0
    Call tabwell_Click(0)
    
    ' ## Check module security
    cmdLessons.Enabled = modMain.blnReadLessons
    cmdDiscuss.Enabled = modMain.blnReadDiscussions
    cmdDocs.Enabled = modMain.blnReadLinkedDocument

   On Error GoTo errunithandler
   
'   'Add YFC 20241123 (Update Satuan di Nothing (Offset X) dan Easting (Offset Y) sesuai setting field units)
'   Label15.Caption = Replace(Label15.Caption, "(x)", "(" & cu.Label("Well_Table", "Easting") & ")")
'   label16.Caption = Replace(label16.Caption, "(x)", "(" & cu.Label("Well_Table", "Northing") & ")")
   
   'Add YFC 20250117 (Update Hardcode)
   Label15.Caption = Replace(Label15.Caption, "(x)", "(m)")
   label16.Caption = Replace(label16.Caption, "(x)", "(m)")
   
   EnableSlotControls   'Enable/Disable slot linked controls
   
   Exit Sub
exit_sub:

   'If Not bUsingPlatform Then
   '   Label47.Enabled = False
   '   txtWell(10).Enabled = False
   '   cmdPlatformSlot.Enabled = False
   '   Label47.Visible = False
   '   txtWell(10).Visible = False
   '   cmdPlatformSlot.Visible = False
   'End If
   
   'EnableSlotControls
   'EnableSlotControls   'Enable/Disable slot linked controls
   
    If UCase(Left$(txtWell(0).Text, 12)) = "EXAMPLE WELL" Then
        txtWell(0).Locked = True
        txtWell(0).BackColor = NOEDIT_BACKCOLOUR
    End If

    Exit Sub

err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

'Add YFC 20241123 (Update Satuan di Nothing (Offset X) dan Easting (Offset Y) sesuai setting field units)
errunithandler:
   Label15.Caption = Replace(Label15.Caption, "(x)", "(m)")
   label16.Caption = Replace(label16.Caption, "(x)", "(m)")
   Resume Next

End Sub

Private Function bWriteOK() As Boolean
   bWriteOK = (modMain.bWriteOK And modMain.blnWriteWellMaint) Or NewWell
End Function

Private Sub EnableSlotControls()
Dim lBackColour As Long

   EnableSlotControlsEx
   Exit Sub
   
   'If bUsingPlatform Then
      If bWellLinkedToSlot Then
         lBackColour = NOEDIT_BACKCOLOUR
         txtGeo(11).Locked = True
      
         txtGeo(0).Locked = True
         txtGeo(1).Locked = True
         txtGeo(15).Locked = True
         txtGeo(17).Locked = True
         txtGeo(14).Locked = True
         txtGeo(16).Locked = True
         txtGeo(2).Locked = True
         txtGeo(3).Locked = True
         txtGeo(12).Locked = True
      
         cboHemi.Locked = True
         cboMeri.Locked = True
         cboNHemi.Locked = True
         
         cmdGeo2Utm.Enabled = False
         cmdUtm2Geo.Enabled = False
         
         tdbgEllipsoid.Enabled = False
         
         txtGeo(11).BackColor = lBackColour
         txtGeo(0).BackColor = lBackColour
         txtGeo(1).BackColor = lBackColour
         txtGeo(15).BackColor = lBackColour
         txtGeo(17).BackColor = lBackColour
         txtGeo(14).BackColor = lBackColour
         txtGeo(16).BackColor = lBackColour
         txtGeo(2).BackColor = lBackColour
         txtGeo(3).BackColor = lBackColour
         txtGeo(12).BackColor = lBackColour
      
         cboHemi.BackColor = lBackColour
         cboMeri.BackColor = lBackColour
         cboNHemi.BackColor = lBackColour
         
         tdbgEllipsoid.BackColor = lBackColour
         
      Else
         lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
         
         txtGeo(11).Locked = (Not bWriteOK)    'WaterDepth
         txtGeo(0).Locked = (Not bWriteOK)
         txtGeo(1).Locked = (Not bWriteOK)
         txtGeo(15).Locked = (Not bWriteOK)
         txtGeo(17).Locked = (Not bWriteOK)
         txtGeo(14).Locked = (Not bWriteOK)
         txtGeo(16).Locked = (Not bWriteOK)
         txtGeo(2).Locked = (Not bWriteOK)
         txtGeo(3).Locked = (Not bWriteOK)
         txtGeo(12).Locked = (Not bWriteOK)
      
         cboHemi.Locked = False
         cboMeri.Locked = False
         cboNHemi.Locked = False
         
         
         cmdGeo2Utm.Enabled = bWriteOK And Current.Project.UTMZone
         cmdUtm2Geo.Enabled = bWriteOK And Current.Project.UTMZone
         
         tdbgEllipsoid.Enabled = bWriteOK
         
         txtGeo(11).BackColor = lBackColour
         txtGeo(0).BackColor = lBackColour
         txtGeo(1).BackColor = lBackColour
         txtGeo(15).BackColor = lBackColour
         txtGeo(17).BackColor = lBackColour
         txtGeo(14).BackColor = lBackColour
         txtGeo(16).BackColor = lBackColour
         txtGeo(2).BackColor = lBackColour
         txtGeo(3).BackColor = lBackColour
         txtGeo(12).BackColor = lBackColour
      
         cboHemi.BackColor = lBackColour
         cboMeri.BackColor = lBackColour
         cboNHemi.BackColor = lBackColour
         
         tdbgEllipsoid.BackColor = lBackColour
      End If
   'End If
   
   
   
   
   
End Sub

Private Sub EnableSlotControlsEx()
Dim lBackColour As Long

'AS-20150819
'•  If user select Local Grid and no slot selected,
'     then Convert LL to EN, Convert EN to LL, UTM Zones, Hemisphere will be deactivate
'     but Latitude, Longitude, Easting, Northing, Geodetic Ellipsoid, Geodetic Datum are active and can be entered/edited by user.
'•  If user select Local Grid with slot selected,
'     then Convert LL to EN, Convert EN to LL, UTM Zones, Hemisphere, Latitude, Longitude,
'     Easting, Northing, Geodetic Ellipsoid, Geodetic Datum are deactivated
'     as all info taken from slot selected (same with as is condition in 5.15).
'•  If user selected UTM Zones with / without slot selected, then follow as-is condition on 5.15.

   If Not Current.Project.UTMZone Then
      If Not bWellLinkedToSlot Then    'Local Grid + No Slot
         
         txtGeo(12).Locked = False 'UTM Zone
         cboNHemi.Locked = False
         cmdGeo2Utm.Enabled = True
         cmdUtm2Geo.Enabled = True
         
         txtGeo(0).Locked = False   'Lat Deg
         txtGeo(15).Locked = False  'Lat Min
         txtGeo(17).Locked = False  'Lat Sec
         cboHemi.Locked = False
         
         txtGeo(1).Locked = False   'Long Deg
         txtGeo(14).Locked = False  'Long Min
         txtGeo(16).Locked = False  'Long Sec
         cboMeri.Locked = False
         
         txtGeo(2).Locked = False   'Easting
         txtGeo(3).Locked = False   'Northing
         tdbgEllipsoid.Enabled = True
         
      Else 'Local Grid + Slot
      
         txtGeo(12).Locked = True 'UTM Zone
         cboNHemi.Locked = True
         cmdGeo2Utm.Enabled = False
         cmdUtm2Geo.Enabled = False
         
         txtGeo(0).Locked = True   'Lat Deg
         txtGeo(15).Locked = True  'Lat Min
         txtGeo(17).Locked = True  'Lat Sec
         cboHemi.Locked = True
         
         txtGeo(1).Locked = True   'Long Deg
         txtGeo(14).Locked = True  'Long Min
         txtGeo(16).Locked = True  'Long Sec
         cboMeri.Locked = True
         
         txtGeo(2).Locked = True   'Easting
         txtGeo(3).Locked = True   'Northing
      
         tdbgEllipsoid.Enabled = False
         
      End If
   Else
      'original behaviour: this is behaviour from 5.15 version
      
      'If bUsingPlatform Then
         If bWellLinkedToSlot Then
            txtGeo(11).Locked = True
         
            txtGeo(0).Locked = True
            txtGeo(1).Locked = True
            txtGeo(15).Locked = True
            txtGeo(17).Locked = True
            txtGeo(14).Locked = True
            txtGeo(16).Locked = True
            txtGeo(2).Locked = True
            txtGeo(3).Locked = True
            txtGeo(12).Locked = True
         
            cboHemi.Locked = True
            cboMeri.Locked = True
            cboNHemi.Locked = True
            
            cmdGeo2Utm.Enabled = False
            cmdUtm2Geo.Enabled = False
            
            tdbgEllipsoid.Enabled = False
            
         Else
            txtGeo(11).Locked = (Not bWriteOK)    'WaterDepth
            txtGeo(0).Locked = (Not bWriteOK)
            txtGeo(1).Locked = (Not bWriteOK)
            txtGeo(15).Locked = (Not bWriteOK)
            txtGeo(17).Locked = (Not bWriteOK)
            txtGeo(14).Locked = (Not bWriteOK)
            txtGeo(16).Locked = (Not bWriteOK)
            txtGeo(2).Locked = (Not bWriteOK)
            txtGeo(3).Locked = (Not bWriteOK)
            txtGeo(12).Locked = (Not bWriteOK)
         
            cboHemi.Locked = False
            cboMeri.Locked = False
            cboNHemi.Locked = False
            
            
            cmdGeo2Utm.Enabled = bWriteOK And Current.Project.UTMZone
            cmdUtm2Geo.Enabled = bWriteOK And Current.Project.UTMZone
            
            tdbgEllipsoid.Enabled = bWriteOK
            
         End If
      'End If
   End If
   
   'set backcolor by locked/enabled value
   txtGeo(11).BackColor = IIf(Not txtGeo(11).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(0).BackColor = IIf(Not txtGeo(0).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(1).BackColor = IIf(Not txtGeo(1).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(15).BackColor = IIf(Not txtGeo(15).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(17).BackColor = IIf(Not txtGeo(17).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(14).BackColor = IIf(Not txtGeo(14).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(16).BackColor = IIf(Not txtGeo(16).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(2).BackColor = IIf(Not txtGeo(2).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(3).BackColor = IIf(Not txtGeo(3).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   txtGeo(12).BackColor = IIf(Not txtGeo(12).Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)

   cboHemi.BackColor = IIf(Not cboHemi.Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   cboMeri.BackColor = IIf(Not cboMeri.Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   cboNHemi.BackColor = IIf(Not cboNHemi.Locked, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   
   tdbgEllipsoid.BackColor = IIf(tdbgEllipsoid.Enabled, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Set rs_WDS = Nothing
    Set cu = Nothing

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetWellData
         '.GetFormationData
         '.GetCasingData
         '.GetPlugData
         '.GetTargetData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub


Private Sub Frame1_Click()
  dbService.Visible = False
End Sub


Private Sub Frame3_Click()
  dbService.Visible = False
End Sub

Private Sub Frame4_Click()
  dbService.Visible = False
End Sub



Private Sub Label13_Click()
  dbService.Visible = False
End Sub

Private Sub Label14_Click()
  dbService.Visible = False
End Sub

Private Sub Label15_Click()
  dbService.Visible = False
End Sub

Private Sub Label16_Click()
  dbService.Visible = False
End Sub

Private Sub Label19_Click()
  dbService.Visible = False
End Sub

Private Sub Label2_Click()
  dbService.Visible = False
End Sub

Private Sub Label34_Click()
  dbService.Visible = False
End Sub

Private Sub Label36_Click()
  dbService.Visible = False
End Sub

Private Sub Label37_Click()
  dbService.Visible = False
End Sub

Private Sub Label38_Click()
  dbService.Visible = False
End Sub

Private Sub Label40_Click()
  dbService.Visible = False
End Sub


Private Sub Label5_Click()
  dbService.Visible = False
End Sub



Private Sub lblElevationType_Click()
  dbService.Visible = False
End Sub

Private Sub lblPermanent_Datum_Click()
  dbService.Visible = False
End Sub

Private Sub lblRig_KB_above_Datum_Click()
  dbService.Visible = False
End Sub

Private Sub lblRig_RT_above_Datum_Click()
  dbService.Visible = False
End Sub

Private Sub lblWater_Depth_Click()
  dbService.Visible = False
End Sub

Private Sub mskAFE_Amount_Change()
   If IsNumeric(mskAFE_Amount.Text) Then
      txtAFE_Amount.Text = Format(CCur(mskAFE_Amount.Text), "Currency")
      
      If CCur(mskAFE_Amount.Text) <> 0 Then
         If Len(txtTotalWellCost.Text) > 0 Then
            lblCostPct.Caption = Format(CCur(txtTotalWellCost.Text) / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
         Else
            lblCostPct.Caption = "0.0%"
         End If
      Else
         lblCostPct.Caption = "0.0%"
      End If
   End If
End Sub


Private Sub mskAFE_Amount_GotFocus()
   txtAFE_Amount.Visible = False
   mskAFE_Amount.ZOrder
End Sub


Private Sub mskAFE_Amount_LostFocus()
   txtAFE_Amount.Visible = True
   txtAFE_Amount.ZOrder
End Sub


Private Sub mskAFE_Amount_Validate(Cancel As Boolean)
   If Not IsNumeric(mskAFE_Amount.Text) Then
      MsgBox VERRORMSG & "'AFE Amount'" & VNOTDOUBLE
      Cancel = True
   End If
End Sub

Private Function GetStartDateSection(ByVal DPAuto As String) As Date
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   
   
   Set rs_Recordset = Nothing
   sSql = "select Start_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " and DPAuto = " & SqlGUID(DPAuto) & " "
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset!Start_Section_Date)) Then
       GetStartDateSection = rs_Recordset!Start_Section_Date
   End If
   
   Set rs_Recordset = Nothing
End Function

Private Function GetEndDateSection(ByVal DPAuto As String) As Date
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   
   
   Set rs_Recordset = Nothing
   sSql = "select Start_Section_Date, End_Section_Date from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & " and DPAuto = " & SqlGUID(DPAuto) & " "
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset!End_Section_Date)) Then
       GetEndDateSection = rs_Recordset!End_Section_Date
'   Else
'       GetEndDateSection = rs_Recordset!Start_Section_Date
   End If
   
   Set rs_Recordset = Nothing
End Function

Private Function CalculateDateDiff(ByVal dateFrom As Date, ByVal dateTo As Date) As String
   Dim dDateDiff As Double
   Dim sDateDiff As String
   
   dDateDiff = DateDiff("s", dateFrom, dateTo) / 3600
   dDateDiff = dDateDiff / 24
   sDateDiff = Format(Str$(dDateDiff), "##,##0.00")
   
   CalculateDateDiff = sDateDiff
End Function

Private Sub CalculateTotalWellCost()
   Dim postDrillingCost As Currency
   Dim preDrillingCost As Currency
   Dim totalWellCost As Currency
   Dim sSql As String
   Dim rs As ADODB.Recordset
   Dim sDateDiff As String
   Dim dDateDiff As Double
   totalWellCost = 0
   
   postDrillingCost = CCur(modMain.GetPostDillingCost)
   preDrillingCost = CCur(modMain.GetPreDillingCost)
   
   If optBatchType(1).Value = True Then
      If (IsNull(dtpDate(3).Value) = False) And (IsNull(dtpDate(0).Value) = False) Then
          'sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).Value, dtpDate(3).Value) / 24), "##,##0.00")
          frmWellEdit.txtTotalDaysOnLocation.Text = CalculateDateDiff(dtpDate(0).Value, dtpDate(3).Value) ' sDateDiff
      ElseIf (IsNull(dtpDate(0).Value) = False) And (IsNull(dtpDate(3)) = True) Then
          'sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).Value, Now()) / 24), "##,##0.00")
          frmWellEdit.txtTotalDaysOnLocation.Text = CalculateDateDiff(dtpDate(0).Value, Now()) ' sDateDiff
      ElseIf IsNull(dtpDate(0).Value) Then
        frmWellEdit.txtTotalDaysOnLocation.Text = "0.00"
      End If
      
      'Calculate Total Cost from Morning reports Table
      sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
            & "AS CountOfCost " _
            & " FROM Morning_Report_Table, tblSidetrack " _
            & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
            & " AND tblSidetrack.WellID = " & SqlGUID(Current.Well.ID)
            
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
      Set rs.ActiveConnection = Nothing
      RWEB_Close
        
      If (rs!CountOfCost) = 0 Then
          txtTotalWellCost.Text = Format(0, "Currency") ' "0"
          txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
          lblCostPct.Caption = "0.0%"
      Else
          totalWellCost = rs.Fields("TotalCost").Value + preDrillingCost + postDrillingCost
          'txtTotalWellCost.Text = Format(rs.fields("TotalCost").value, "Currency")
          txtTotalWellCost.Text = Format(totalWellCost, "Currency")
          
          txtAvgDailyCost.Text = Format(rs.Fields("AverageCost").Value, "Currency")
          If CCur(mskAFE_Amount.Text) > 0 Then
            'lblCostPct.Caption = Format(rs.fields("TotalCost").value / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
            lblCostPct.Caption = Format(totalWellCost / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
          Else
            lblCostPct.Caption = "0.0%"
          End If
      End If
   Else
      'Calculate Total Cost from Drilling Phase
      Dim startDateSection As String
      Dim endDateSection As String
      Dim startDateSectionForDays As String
      Dim cumDay As Currency
      Dim totalDailyCost As Currency
      Dim totalAveDailyCost As Currency
      Dim totalCumDay As Currency
      Dim decMinute As Currency
      Dim decHour As Currency
      Dim i As Integer
      Dim endDateTemp As Date
      
      cumDay = 0
      totalDailyCost = 0
      totalAveDailyCost = 0
      totalCumDay = 0
      
         
      Dim recDrillingPhase As ADODB.Recordset
      Dim recReportDateLast As ADODB.Recordset
      Dim dtEndDateTemp As String
      Dim pembandingStartDate As String
      Dim pembangingEndDate As String
      
      'sSql = "select DPAuto from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & "  Order By Phase, Start_Section_Date "
      sSql = "select Start_Section_Date, End_Section_Date, IsSpud, IsTdReached from Drilling_Phase where HoleId = " & SqlGUID(Current.Well.HoleID) & "  Order By Phase, Start_Section_Date "
      
      
      RWEB_Open
      Set recDrillingPhase = New ADODB.Recordset
      recDrillingPhase.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
      Set recDrillingPhase.ActiveConnection = Nothing
      RWEB_Close
      
      
      If recDrillingPhase.RecordCount > 0 Then
         recDrillingPhase.MoveFirst
         totalDailyCost = 0
         For i = 0 To recDrillingPhase.RecordCount - 1
            If Not IsNull(recDrillingPhase.Fields("End_Section_Date")) Then
               If Not IsNull(recDrillingPhase.Fields("Start_Section_Date")) And Not IsNull(recDrillingPhase.Fields("End_Section_Date")) Then
                  startDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
                  startDateSectionForDays = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
                  endDateSection = Format(CDate(recDrillingPhase.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm:ss")
                  pembandingStartDate = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm")
                  pembangingEndDate = Format(CDate(recDrillingPhase.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm")
                  
'                  MsgBox ("EndSectionBefore :" & CStr(dtEndDateTemp))
'                  MsgBox ("StartDateSection :" & CStr(pembandingStartDate))
                  
                  
                  If dtEndDateTemp <> "" Then
                     If CDate(dtEndDateTemp) = CDate(pembandingStartDate) Then
                        startDateSection = Format(DateAdd("d", 1, CDate(startDateSectionForDays)), "yyyy-MM-dd hh:mm:ss")
                     End If
                  End If

                  'MsgBox ("StartDateSectionFinal :" & CStr(startDateSection))

'                  decMinute = DateDiff("n", CDate(startDateSection), CDate(endDateSection))
'                  decHour = decMinute / 60
'                  cumDay = decHour / 24 ' DateDiff("d", CDate(startDateSection), CDate(endDateSection))
                  
                  cumDay = getDays(startDateSectionForDays, endDateSection)
                  
                  totalCumDay = totalCumDay + CCur(cumDay)
                  
'                  MsgBox ("Start Section: " & startDateSectionForDays & ", End Section :" & endDateSection & " ,Total Days: " & cumDay)
'                  MsgBox ("Total Kumulatif Days: " & totalCumDay)
            
                  sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
                     & "AS CountOfCost " _
                     & " FROM Morning_Report_Table, tblSidetrack " _
                     & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
                     & " AND tblSidetrack.HoleID = " & SqlGUID(Current.Well.HoleID) & " AND Morning_Report_Table.Report_Date >= '" & Format(startDateSection, "yyyy-MM-dd") & "' AND Morning_Report_Table.Report_Date <= '" & Format(endDateSection, "yyyy-MM-dd") & "' "
      
      
                  RWEB_Open
                  Set rs = New ADODB.Recordset
                  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
                  Set rs.ActiveConnection = Nothing
                  RWEB_Close
      
                  If (rs!CountOfCost) = 0 Then
                     totalDailyCost = totalDailyCost + 0
                  Else
                     totalDailyCost = totalDailyCost + CCur(rs.Fields("TotalCost").Value)
                  End If
               End If
               
               dtEndDateTemp = pembangingEndDate
               
            Else
               If i = recDrillingPhase.RecordCount - 1 Then
                  If IsNull(recDrillingPhase.Fields("IsSpud")) And IsNull(recDrillingPhase.Fields("IsTdReached")) Then
                     startDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
                     pembandingStartDate = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm")
                  
                     
                     sSql = "select top 1 Report_Date from Morning_Report_Table where HoleId = " & SqlGUID(Current.Well.HoleID) & "  Order By Report_Date Desc "
                     RWEB_Open
                     Set recReportDateLast = New ADODB.Recordset
                     recReportDateLast.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
                     Set recReportDateLast.ActiveConnection = Nothing
                     RWEB_Close

                     If recReportDateLast.RecordCount > 0 Then
                        If Not b6AM Then
                           endDateSection = Format(recReportDateLast.Fields("Report_Date") + (TimeValue("23:59:59")), "yyyy-MM-dd hh:mm:ss")
                        Else
                           endDateSection = Format(recReportDateLast.Fields("Report_Date") + (TimeValue("05:59:59")), "yyyy-MM-dd hh:mm:ss")
                        End If
                     Else
                        endDateSection = startDateSection
                     End If
                     
                     If dtEndDateTemp <> "" Then
                        If CDate(dtEndDateTemp) = CDate(pembandingStartDate) Then
                           startDateSection = Format(DateAdd("d", 1, CDate(startDateSection)), "yyyy-MM-dd hh:mm:ss")
                        End If
                     End If
                     
                     cumDay = getDays(startDateSection, endDateSection)

                     totalCumDay = totalCumDay + CCur(cumDay)
               
'                     MsgBox ("Start Section: " & startDateSection & ", End Section :" & endDateSection & " ,Total Days: " & cumDay)
'                     MsgBox ("Total Kumulatif Days: " & totalCumDay)
                  
                     sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
                        & "AS CountOfCost " _
                        & " FROM Morning_Report_Table, tblSidetrack " _
                        & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
                        & " AND tblSidetrack.HoleID = " & SqlGUID(Current.Well.HoleID) & " AND Morning_Report_Table.Report_Date >= '" & Format(startDateSection, "yyyy-MM-dd") & "' AND Morning_Report_Table.Report_Date <= '" & Format(endDateSection, "yyyy-MM-dd") & "' "
         
         
                     RWEB_Open
                     Set rs = New ADODB.Recordset
                     rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
                     Set rs.ActiveConnection = Nothing
                     RWEB_Close
         
                     If (rs!CountOfCost) = 0 Then
                        totalDailyCost = totalDailyCost + 0
                     Else
                        totalDailyCost = totalDailyCost + CCur(rs.Fields("TotalCost").Value)
                     End If
                  End If
               End If
            End If
            
            
            
            'startDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
            
            
            'If IsNull(recDrillingPhase.Fields("End_Section_Date")) Then
'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
'               If i = recDrillingPhase.RecordCount - 1 Then
'                  If IsNull(recDrillingPhase.Fields("IsSpud")) And IsNull(recDrillingPhase.Fields("IsTdReached")) Then
'                     sSql = "select top 1 Report_Date from Morning_Report_Table where HoleId = " & SqlGUID(Current.Well.HoleID) & "  Order By Report_Date Desc "
'                     RWEB_Open
'                     Set recReportDateLast = New ADODB.Recordset
'                     recReportDateLast.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'                     Set recReportDateLast.ActiveConnection = Nothing
'                     RWEB_Close
'
'                     If recReportDateLast.RecordCount > 0 Then
'                        If Not b6AM Then
'                           endDateSection = Format(recReportDateLast.Fields("Report_Date") + (TimeValue("23:59:59")), "yyyy-MM-dd hh:mm:ss")
'                        Else
'                           endDateSection = Format(recReportDateLast.Fields("Report_Date") + (TimeValue("05:59:59")), "yyyy-MM-dd hh:mm:ss")
'                        End If
'                     Else
'                        endDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'                     End If
'                  Else
'                     endDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'                  End If
'               Else
'                  endDateSection = Format(CDate(recDrillingPhase.Fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'               End If
'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
               
               
'               'endDateSection = Format(CDate(recDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
'            Else
'               endDateSection = Format(CDate(recDrillingPhase.Fields("End_Section_Date")), "yyyy-MM-dd hh:mm:ss")
               
               
               
            'End If
            
            'MsgBox ("Penjumlahan Well Total:" & endDateSection & " - " & startDateSection)
            
'            decMinute = DateDiff("n", CDate(startDateSection), CDate(endDateSection))
'            decHour = decMinute / 60
'            cumDay = decHour / 24 ' DateDiff("d", CDate(startDateSection), CDate(endDateSection))
            
'            totalCumDay = totalCumDay + CCur(cumDay)
'
'            sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'               & "AS CountOfCost " _
'               & " FROM Morning_Report_Table, tblSidetrack " _
'               & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
'               & " AND tblSidetrack.HoleID = " & SqlGUID(Current.Well.HoleID) & " AND Morning_Report_Table.Report_Date >= '" & Format(startDateSection, "yyyy-MM-dd") & "' AND Morning_Report_Table.Report_Date <= '" & Format(endDateSection, "yyyy-MM-dd") & "' "
'
'
'            RWEB_Open
'            Set rs = New ADODB.Recordset
'            rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
'            Set rs.ActiveConnection = Nothing
'            RWEB_Close
'
'            If (rs!CountOfCost) = 0 Then
'               totalDailyCost = totalDailyCost + 0
'            Else
'               totalDailyCost = totalDailyCost + CCur(rs.Fields("TotalCost").Value)
'            End If
            
            recDrillingPhase.MoveNext
         Next i
         
'         MsgBox ("Daily Cost: " & CStr(totalDailyCost))
'         MsgBox ("Pre Drilling Cost: " & CStr(preDrillingCost))
'         MsgBox ("Post Drilling: " & CStr(postDrillingCost))
'         MsgBox ("Total Well Cost: " & CStr(totalWellCost))
'         MsgBox ("Total Days: " & CStr(totalCumDay))
'         MsgBox ("Average Cost: " & CStr(totalAveDailyCost))
'
         
         If totalCumDay > 0 Then
            totalWellCost = totalDailyCost + preDrillingCost + postDrillingCost
            totalAveDailyCost = totalWellCost / totalCumDay
         Else
            totalWellCost = totalDailyCost + preDrillingCost + postDrillingCost
            totalAveDailyCost = 0
         End If
         
         txtTotalWellCost.Text = Format(totalWellCost, "Currency")
         txtAvgDailyCost.Text = Format(totalAveDailyCost, "Currency")
            
         If totalWellCost > 0 Then
            If mskAFE_Amount.Text = "" Then
               lblCostPct.Caption = "0.0%"
            Else
               If CCur(mskAFE_Amount.Text) > 0 Then
                 lblCostPct.Caption = Format(totalWellCost / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
               Else
                 lblCostPct.Caption = "0.0%"
               End If
            End If
         Else
            lblCostPct.Caption = "0.0%"
         End If
         
      Else
         totalWellCost = preDrillingCost + postDrillingCost
         totalAveDailyCost = 0
         
         txtTotalWellCost.Text = Format(totalWellCost, "Currency")
         txtAvgDailyCost.Text = Format(totalAveDailyCost, "Currency")
         lblCostPct.Caption = "0.0%"
      End If
      
      sDateDiff = Format(totalCumDay, "##,##0.00")
      frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff ' CStr(decTotalDays)
   End If
   
   
   'recDrillingPhase.Close
   Set recDrillingPhase = Nothing
   'rs.Close
   Set rs = Nothing
   
   

End Sub

Private Sub getRBRTDatum()
   Dim sSql As String
   
   If optBatchType(1).Value = True Then
      Set rs_RBRTDatum = New ADODB.Recordset
      RWEB_Open
      sSql = "SELECT Rig_KB_above_Datum, Rig_RT_above_Datum, ContractorTypeLinkID, Rig_Name FROM Well_Table " _
          & " WHERE Seq = " & SqlChar(Current.Well.ID)
      rs_RBRTDatum.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rs_RBRTDatum.Properties("Update Criteria") = adCriteriaKey
      Set rs_RBRTDatum.ActiveConnection = Nothing
      RWEB_Close
   Else
      Set rs_RBRTDatum = New ADODB.Recordset
      RWEB_Open
      sSql = "SELECT top 1 Rig_KB_above_Datum, Rig_RT_above_Datum, ContractorTypeLinkID, Rig_Name FROM Drilling_Rig " _
          & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) & " Order By Phase DESC,  Date_Time_On_Contract DESC "
      rs_RBRTDatum.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      rs_RBRTDatum.Properties("Update Criteria") = adCriteriaKey
      Set rs_RBRTDatum.ActiveConnection = Nothing
      RWEB_Close
    End If
End Sub

Private Sub getRefreshDrillingChoice()
   Dim rs As New ADODB.Recordset
   Dim xServ As XArrayDB
   Dim i As Integer
   Dim sSql As String
   Dim strCaption As String
   Dim X As Variant
   Dim sDateDiff As String
   
   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   
   
   SetDateTimes 0, 6
   
   Call CalculateTotalWellCost
   

   
   Call getRBRTDatum
   '   set contractor cbo
    bKeepOpenService = True
   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSql = " SELECT   LU_MasterContractors.ContractorName, LU_ContractorTypes.ContractorType, LU_ContractorTypeLink.ContractorTypeLinkID "
      sSql = sSql & " FROM     LU_MasterContractors,LU_ContractorTypes,LU_ContractorTypeLink "
      sSql = sSql & " WHERE  LU_ContractorTypes.ContractorTypeID = LU_ContractorTypeLink.ContractorTypeID "
      sSql = sSql & " AND    LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID "
      sSql = sSql & " ORDER BY LU_ContractorTypes.ContractorType,LU_MasterContractors.ContractorName"
   Else
      sSql = " SELECT   LU_MasterContractors.ContractorName, " _
           & "          LU_ContractorTypes.ContractorType, " _
           & "          LU_ContractorTypeLink.ContractorTypeLinkID " _
           & " FROM     LU_MasterContractors INNER JOIN (LU_ContractorTypes " _
           & "          INNER JOIN LU_ContractorTypeLink ON " _
           & "          LU_ContractorTypes.ContractorTypeID = " _
           & "          LU_ContractorTypeLink.ContractorTypeID) ON " _
           & "          LU_MasterContractors.ContractorID = " _
           & "          LU_ContractorTypeLink.ContractorID " _
           & " ORDER BY LU_ContractorTypes.ContractorType,LU_MasterContractors.ContractorName"
   End If
   
    'YFC 20240108 Update Methode GetDisconnectedRecordset
   Set rs = New ADODB.Recordset
   Set rs = GetDisconnectedRecordset(sSql)
    
   Set xServ = New XArrayDB
   xServ.ReDim 0, 0, 0, 2
    
   Set dbService.Array = xServ
    
   If rs.State <> adStateClosed Then
        rs.MoveFirst
        i = 0
        Do While Not rs.EOF
            xServ(i, 0) = rs.Fields("ContractorTypeLinkID").Value
            xServ(i, 1) = rs.Fields("ContractorName").Value    'Previously 2
            xServ(i, 2) = rs.Fields("ContractorType").Value    'Previously 1
            
            rs.MoveNext
            If Not rs.EOF Then
                i = i + 1
                xServ.AppendRows 1
            End If
        Loop
   End If
    
   dbService.ReBind
    
   If rs.State <> adStateClosed Then
        rs.Close
   End If
   
   X = cu.getX("Well_Table", "Permanent_Datum", rs_WDS.Fields("Permanent_Datum"))
   
   strCaption = "Rig KB above Datum"
   lblRig_KB_above_Datum.Caption = strCaption & " (" & cu.Label & ")"
   
   strCaption = "Rig RT above Datum "
   lblRig_RT_above_Datum.Caption = strCaption & " (" & cu.Label & ")"
   
   If rs_RBRTDatum.RecordCount > 0 Then
       X = cu.getX("Well_Table", "Rig_KB_above_Datum", rs_RBRTDatum.Fields("Rig_KB_above_Datum"))
       txtGeo(8) = IIf(IsNull(X), "", Format(X, "#.00"))
       txtGeo(8).Tag = txtGeo(8).Text
   
       X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs_RBRTDatum.Fields("Rig_RT_above_Datum"))
       txtGeo(9) = IIf(IsNull(X), "", Format(X, "#.00"))
       txtGeo(9).Tag = txtGeo(9).Text
       
       txtGeo(13) = IIf(IsNull(rs_RBRTDatum.Fields("Rig_Name")), "", rs_RBRTDatum.Fields("Rig_Name"))
       
       'SetContractorCbo cboContractorName
       If Not IsNull(rs_RBRTDatum.Fields("ContractorTypeLinkId").Value) Then
          i = xServ.Find(0, 0, CStr(rs_RBRTDatum.Fields("ContractorTypeLinkId").Value))
          If i >= 0 Then
              txtService.Text = xServ(i, 1) '2)
              dbService.Bookmark = i
          End If
       End If
    Else
       txtGeo(8).Text = ""
       txtGeo(9).Text = ""
       txtGeo(13) = ""
       txtService.Text = ""
    End If
End Sub

Private Sub optBatchType_Click(index As Integer)

   Call getRefreshDrillingChoice
   
'   Dim X As Variant
'   Dim strCaption As String
'   Dim sDateDiff As String
'   Dim sSql As String
'   Dim rs As New ADODB.Recordset
'   Dim xServ As XArrayDB
'   Dim i As Integer
   
'   SetDateTimes 0, 6
   
'   If optBatchType(1) = True Then
'      Label59.Caption = "Days On Location"
'   Else
'      Label59.Caption = "Total Days on Well"
'   End If
   
   
   

'   Dim sSql As String
'   Dim rs As ADODB.Recordset
'   Dim sDateDiff As String
'
'   SetDateTimes 0, 6
'
'   '   Calculate Total Cost from Morning reports Table
'      If optBatchType(1) = True Then
'           Label59.Caption = "Days On Location"
'
'            'sSQL = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'               & "AS CountOfCost " _
'               & " FROM Morning_Report_Table " _
'               & " WHERE HoleId=" & SqlGUID(HoleId) 'WellID)
'           sSql = "SELECT SUM(Daily_Cost) AS TotalCost, AVG(Daily_Cost) AS AverageCost, COUNT(Daily_Cost) " _
'               & "AS CountOfCost " _
'               & " FROM Morning_Report_Table, tblSidetrack " _
'               & " WHERE Morning_Report_Table.HoleId=tblSidetrack.HoleID " _
'               & " AND tblSidetrack.WellID = " & SqlGUID(Current.Well.ID)
'
''           RWEB_Open
''           Set rs = New ADODB.Recordset
''           rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''           Set rs.ActiveConnection = Nothing
''           RWEB_Close
'
'           'YFC 20240108 Update Methode GetDisconnectedRecordset
'           Set rs = New ADODB.Recordset
'           Set rs = GetDisconnectedRecordset(sSql)
'
'           If (rs!CountOfCost) = 0 Then
'             txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'             txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'             lblCostPct.Caption = "0.0%"
'           Else
'             'txtTotalWellCost.Text = "" & "$" & CCur(rs![Total Cost])
'             'txtAvgDailyCost.Text = "$" & CCur(rs![Average Cost])
'             txtTotalWellCost.Text = Format(rs.fields("TotalCost").value, "Currency")
'             txtAvgDailyCost.Text = Format(rs.fields("AverageCost").value, "Currency")
'             If CCur(mskAFE_Amount.Text) > 0 Then
'               lblCostPct.Caption = Format(rs.fields("TotalCost").value / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'             Else
'               lblCostPct.Caption = "0.0%"
'             End If
'           End If
'
'         ' Days on Location
''           If (IsNull(dtpDate(3).value) = False) And (IsNull(dtpDate(0).value) = False) Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(3).value) / 24), "##,##0.00")
''               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
''           ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(3)) = True) Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
''               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
''           ElseIf IsNull(dtpDate(0).value) Then
''             frmWellEdit.txtTotalDaysOnLocation.Text = ""
''           End If
'
'           If (IsNull(dtpDate(6).value) = False) And (IsNull(dtpDate(0).value) = False) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, dtpDate(6).value) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf (IsNull(dtpDate(0).value) = False) And (IsNull(dtpDate(6)) = True) Then
'               sDateDiff = Format(Str$(DateDiff("h", dtpDate(0).value, Now()) / 24), "##,##0.00")
'               frmWellEdit.txtTotalDaysOnLocation.Text = sDateDiff
'           ElseIf IsNull(dtpDate(0).value) Then
'             frmWellEdit.txtTotalDaysOnLocation.Text = ""
'           End If
'
''         ' Days on Contract
''           If (IsNull(dtpDate(5).value) = False) And (IsNull(dtpDate(4).value) = False) Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, dtpDate(5).value) / 24), "##,##0.00")
''               frmWellEdit.txtDaysOnContract.Text = sDateDiff
''           ElseIf IsNull(dtpDate(4).value) = False Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(4).value, Now()) / 24), "##,##0.00")
''               frmWellEdit.txtDaysOnContract.Text = sDateDiff
''           ElseIf IsNull(dtpDate(4).value) Then
''             frmWellEdit.txtDaysOnContract.Text = ""
''           End If
''
''         ' Days from spud
''           If IsNull(dtpDate(1).value) = False And IsNull(dtpDate(3).value) = False Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, dtpDate(3).value) / 24), "##,##0.00")
''               frmWellEdit.txtDaysFromSpud.Text = sDateDiff
''           ElseIf IsNull(dtpDate(1).value) = False Then
''               sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, Now()) / 24), "##,##0.00")
''               frmWellEdit.txtDaysFromSpud.Text = sDateDiff
''           ElseIf IsNull(dtpDate(1).value) Then
''               frmWellEdit.txtDaysFromSpud.Text = ""
''           End If
'
'           If rs.State <> adStateClosed Then
'               rs.Close
'           End If
'      Else
'         Dim rsDrillingPhase As ADODB.Recordset
'         Dim rsDrillingRig As ADODB.Recordset
'         Dim rsMorning As ADODB.Recordset
'
'         Dim intI As Integer
'         Dim sStart As String
'         Dim sEnd As String
'         Dim decTotalCost As Variant
'         Dim decTotalDays As Variant
'         Dim decAverage As Variant
'         Dim decTotalContract As Variant
'
'         Label59.Caption = "Total Days on Well"
'
'
'
'         sSql = "Select  Start_Section_Date, End_Section_Date From Drilling_Phase " _
'               & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud is null And IsTdReached is null" _
'               & " Order By Start_Section_Date Asc  "
'
'
''         RWEB_Open
''         Set rsDrillingPhase = New ADODB.Recordset
''         rsDrillingPhase.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''         Set rsDrillingPhase.ActiveConnection = Nothing
''         RWEB_Close
'
'         'YFC 20240108 Update Methode GetDisconnectedRecordset
'         Set rsDrillingPhase = New ADODB.Recordset
'         Set rsDrillingPhase = GetDisconnectedRecordset(sSql)
'
'         decTotalCost = 0
'         decTotalDays = 0
'         If rsDrillingPhase.RecordCount > 0 Then
'            rsDrillingPhase.MoveFirst
'            Do While Not rsDrillingPhase.EOF
'               sStart = Format(CDate(rsDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd")
'               If IsNull(rsDrillingPhase.fields("End_Section_Date")) Then
'                  sEnd = Format(CDate(rsDrillingPhase.fields("Start_Section_Date")), "yyyy-MM-dd")
'               Else
'                  sEnd = Format(CDate(rsDrillingPhase.fields("End_Section_Date")), "yyyy-MM-dd")
'               End If
'
'               sSql = "Select SUM(Daily_Cost) as Daily_Cost  From Morning_Report_Table Where Report_Date between '" & sStart & "' and '" & sEnd & "'"
'
''               RWEB_Open
''               Set rsMorning = New ADODB.Recordset
''               rsMorning.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''               Set rsMorning.ActiveConnection = Nothing
''               RWEB_Close
'
'               'YFC 20240108 Update Methode GetDisconnectedRecordset
'               Set rsMorning = New ADODB.Recordset
'               Set rsMorning = GetDisconnectedRecordset(sSql)
'
'               If rsMorning.RecordCount > 0 Then
'                  decTotalCost = decTotalCost + SafeCurrency(rsMorning.fields("Daily_Cost")) '  CDbl(rsMorning.fields("Daily_Cost"))
'                  decTotalDays = decTotalDays + CCur(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24) 'CDbl(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24)
'               End If
'
'               rsDrillingPhase.MoveNext
'            Loop
'
'            decTotalCost = decTotalCost + SafeCurrency(rs_WDS.fields("PreDrilling_Cost"))
'            decTotalCost = decTotalCost + SafeCurrency(rs_WDS.fields("PostDrilling_Cost"))
'
''            If Not IsNull(rs_WDS.fields("PreDrilling_Cost")) Then
''               decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PreDrilling_Cost"))
''            End If
''
''            If Not IsNull(rs_WDS.fields("PostDrilling_Cost")) Then
''               decTotalCost = decTotalCost + CDbl(rs_WDS.fields("PostDrilling_Cost"))
''            End If
'
'            decAverage = decTotalCost / decTotalDays
'
'            txtTotalWellCost.Text = Format(decTotalCost, "Currency")
'            txtAvgDailyCost.Text = Format(decAverage, "Currency")
'            If CCur(mskAFE_Amount.Text) > 0 Then
'              lblCostPct.Caption = Format(decTotalCost / CCur(mskAFE_Amount.Text) * 100, "0.0") & "%"
'            Else
'              lblCostPct.Caption = "0.0%"
'            End If
'         Else
'            txtTotalWellCost.Text = Format(0, "Currency") ' "0"
'            txtAvgDailyCost.Text = Format(0, "Currency") ' "0"
'            lblCostPct.Caption = "0.0%"
'         End If
'
'         ' Days on Location
'        frmWellEdit.txtTotalDaysOnLocation.Text = CStr(decTotalDays)
'
''        ' Days on Contract
''        sSql = "Select Date_Time_On_Contract, Date_Time_Off_Contract from Drilling_Rig  " _
''               & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " " _
''               & " Order By Rig_RT_Above_Datum Asc "
''
''        RWEB_Open
''        Set rsDrillingRig = New ADODB.Recordset
''        rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''        Set rsDrillingRig.ActiveConnection = Nothing
''        RWEB_Close
''        If rsDrillingRig.RecordCount > 0 Then
''            intTotalContract = 0
''            rsDrillingRig.MoveFirst
''            Do While Not rsDrillingRig.EOF
''               If Not IsNull(rsDrillingRig.fields("Date_Time_On_Contract")) Then
''                  sStart = rsDrillingRig.fields("Date_Time_On_Contract")
''
''                  If IsNull(rsDrillingRig.fields("Date_Time_Off_Contract")) Then
''                     sEnd = DateTime.Now
''                  Else
''                     sEnd = rsDrillingRig.fields("Date_Time_Off_Contract")
''                  End If
''
''                  intTotalContract = intTotalContract + CDbl(DateDiff("h", CDate(sStart), CDate(sEnd)) / 24)
''               End If
''
'''               If IsNull(rsDrillingRig.fields("Date_Time_On_Contract")) Then
'''                  sStart = DateTime.Now
'''               Else
'''                  sStart = rsDrillingRig.fields("Date_Time_On_Contract")
'''               End If
'''
'''               If IsNull(rsDrillingRig.fields("Date_Time_Off_Contract")) Then
'''                  sEnd = DateTime.Now
'''               Else
'''                  sEnd = rsDrillingRig.fields("Date_Time_Off_Contract")
'''               End If
''
''               rsDrillingRig.MoveNext
''            Loop
''        End If
''
''        sDateDiff = Format(intTotalContract, "##,##0.00")
''        frmWellEdit.txtDaysOnContract.Text = sDateDiff
''
''        Dim sAcuan As String
''        Dim rsReport As New ADODB.Recordset
''        Dim sReport As String
''        sSql = "select top 1 report_date From Morning_Report_Table Where HoleID = " & SqlGUID(Current.Well.HoleID) & " Order By Report_Date Desc"
''        RWEB_Open
''        rsReport.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''        Set rsReport.ActiveConnection = Nothing
''        RWEB_Close
''        If rsReport.RecordCount > 0 Then
''            If Not b6AM Then
''               sReport = Format(rsReport.fields("report_date") + (TimeValue("23:59:59")), "yyyy-MM-dd hh:mm:ss")
''            Else
''               sReport = Format(rsReport.fields("report_date") + (TimeValue("05:59:59")), "yyyy-MM-dd hh:mm:ss")
''            End If
''
''        Else
''            sReport = "1800/01/01"
''        End If
''
''
''        Dim rsRigReleased As New ADODB.Recordset
''        Dim sRigReleased As String
''        sSql = "Select Top 1 Date_Time_Rig_Released From Drilling_Rig Where HoleId = " & SqlGUID(Current.Well.HoleID) & " Order By Date_Time_Rig_Released Desc  "
''        RWEB_Open
''        rsRigReleased.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''        Set rsRigReleased.ActiveConnection = Nothing
''        RWEB_Close
''        If rsRigReleased.RecordCount > 0 Then
''            sRigReleased = rsRigReleased.fields("Date_Time_Rig_Released")
''        Else
''            sRigReleased = "1800/01/01"
''        End If
''
''
''        sAcuan = sReport
''        If CDate(sRigReleased) > CDate(sReport) Then
''            sAcuan = sRigReleased
''        End If
''
''
''        Dim sSpud As String
''        Dim sSpudBefore As String
''        Dim intTotalSpud As Double
''        sSql = "Select  Start_Section_Date From drilling_phase " _
''               & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud = 1" _
''               & " Order By Start_Section_Date Asc  "
''
''        RWEB_Open
''        Set rsDrillingRig = New ADODB.Recordset
''        rsDrillingRig.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''        Set rsDrillingRig.ActiveConnection = Nothing
''        RWEB_Close
''
''        Dim rsDrillingRigBySpud As New ADODB.Recordset
''
''        If rsDrillingRig.RecordCount > 0 Then
''            sSpud = Format(CDate(rsDrillingRig.fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
''            sSpudBefore = Format(CDate(rsDrillingRig.fields("Start_Section_Date")), "yyyy-MM-dd hh:mm:ss")
''
''            If CDate(sAcuan) < CDate(sSpud) Then
''            Else
''               sSql = "Select  *  FROM Drilling_Phase " _
''                  & " Where HoleId = " & SqlGUID(Current.Well.HoleID) & " And IsSpud is null And Start_Section_Date > '" & sSpud & "'" _
''                  & " Order By Start_Section_Date Asc  "
''
''               RWEB_Open
''               rsDrillingRigBySpud.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
''               Set rsDrillingRigBySpud.ActiveConnection = Nothing
''               RWEB_Close
''
''               If rsDrillingRigBySpud.RecordCount > 0 Then
''                  rsDrillingRigBySpud.MoveFirst
''                  Do While Not rsDrillingRigBySpud.EOF
''                     If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
''                        sEnd = rsDrillingRigBySpud.fields("Start_Section_Date")
''                     Else
''                        sEnd = rsDrillingRigBySpud.fields("End_Section_Date")
''                     End If
''
''                     If CDate(sAcuan) < CDate(sEnd) Then
''                        If CDate(sAcuan) > CDate(sSpud) Then
''                            sSpudBefore = sSpud
''                        End If
''                        intTotalSpud = intTotalSpud + CDbl(DateDiff("h", CDate(sSpudBefore), CDate(sAcuan)) / 24)
''                        Exit Do
''                     Else
''                        If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
''                           intTotalSpud = intTotalSpud + CDbl(DateDiff("h", CDate(sSpud), CDate(sAcuan)) / 24)
''                        Else
''                           sEnd = rsDrillingRigBySpud.fields("End_Section_Date")
''                           intTotalSpud = intTotalSpud + CDbl(DateDiff("h", CDate(sSpud), CDate(sEnd)) / 24)
''                        End If
''
''                        If IsNull(rsDrillingRigBySpud.fields("End_Section_Date")) Then
''                           sSpudBefore = rsDrillingRigBySpud.fields("Start_Section_Date")
''                        Else
''                           sSpudBefore = rsDrillingRigBySpud.fields("End_Section_Date")
''                        End If
''                     End If
''
''                     rsDrillingRigBySpud.MoveNext
''                  Loop
''               End If
''            End If
''
''        End If
''
''
''        sDateDiff = Format(intTotalSpud, "##,##0.00")
''        frmWellEdit.txtDaysFromSpud.Text = sDateDiff
'
'
''      ' Days from spud
''        If IsNull(dtpDate(1).value) = False And IsNull(dtpDate(3).value) = False Then
''            sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, dtpDate(3).value) / 24), "##,##0.00")
''            frmWellEdit.txtDaysFromSpud.Text = sDateDiff
''        ElseIf IsNull(dtpDate(1).value) = False Then
''            sDateDiff = Format(Str$(DateDiff("h", dtpDate(1).value, Now()) / 24), "##,##0.00")
''            frmWellEdit.txtDaysFromSpud.Text = sDateDiff
''        ElseIf IsNull(dtpDate(1).value) Then
''            frmWellEdit.txtDaysFromSpud.Text = ""
''        End If
'
''        If rsDrillingPhase.State <> adStateClosed Then
''            rsDrillingPhase.Close
''        End If
''
''        If rsDrillingRig.State <> adStateClosed Then
''            rsDrillingRig.Close
''        End If
''
''        If rsMorning.State <> adStateClosed Then
''            rsMorning.Close
''        End If
        
      'End If
End Sub

Private Sub optOffShore_Click(index As Integer)

    If Not optOffShore(0) Then
      'txtGeo(11).Enabled = False
      txtGeo(11).Enabled = bWriteOK
      txtGeo(11).Visible = True
      lblWater_Depth.Visible = True
      
      txtGeo(10).Enabled = False 'bWriteOK
      txtGeo(10).Visible = False 'True
      lblGL_Elevation.Visible = False
    Else
      txtGeo(10).Enabled = bWriteOK 'False
      txtGeo(10).Visible = True
      lblGL_Elevation.Visible = True
      
      txtGeo(11).Enabled = False 'bWriteOK
      txtGeo(11).Visible = False 'True
      lblWater_Depth.Visible = False
    End If
  
    dbService.Visible = False
  
End Sub

Private Sub rtfDrilling_Change()
    rtfDrilling.DataChanged = True
End Sub

Private Sub rtfdrilling_Click()
    If rtfDrilling.SelLength = 0 Then
        If rtfDrilling.SelBold Then
            'chkBIU(0).Value = CHECKED
            tlbGeoSummary.Buttons("btnBold").Value = tbrPressed
        Else
            'chkBIU(0).Value = False
            tlbGeoSummary.Buttons("btnBold").Value = tbrUnpressed
        End If
        If rtfDrilling.SelItalic Then
            'chkBIU(1).Value = CHECKED
            tlbGeoSummary.Buttons("btnItalic").Value = tbrPressed
        Else
            'chkBIU(1).Value = False
            tlbGeoSummary.Buttons("btnItalic").Value = tbrUnpressed
        End If
        If rtfDrilling.SelUnderline Then
            'chkBIU(2).Value = CHECKED
            tlbGeoSummary.Buttons("btnUnder").Value = tbrPressed
        Else
            'chkBIU(2).Value = False
            tlbGeoSummary.Buttons("btnUnder").Value = tbrUnpressed
        End If
        
        'If rtfdrilling.SelBold Then
        '    chkBIU(3).Value = CHECKED
        'Else
        '    chkBIU(3).Value = False
        'End If
        'If rtfdrilling.SelItalic Then
        '    chkBIU(4).Value = CHECKED
        'Else
        '    chkBIU(4).Value = False
        'End If
        'If rtfdrilling.SelUnderline Then
        '    chkBIU(5).Value = CHECKED
        'Else
        '    chkBIU(5).Value = False
        'End If

    End If
End Sub


Private Sub rtfdrilling_GotFocus()
    tabwell.Tab = 4
    If rtfDrilling.Text = "" Then
        rtfDrilling.Font.Name = "Arial"
        rtfDrilling.Font.Size = "11"
    End If

End Sub


Private Sub rtfDrilling_SelChange()
   tlbGeoSummary.Buttons("btnBold").Value = IIf(rtfDrilling.SelBold, tbrPressed, tbrUnpressed)
   tlbGeoSummary.Buttons("btnItalic").Value = IIf(rtfDrilling.SelItalic, tbrPressed, tbrUnpressed)
   tlbGeoSummary.Buttons("btnUnder").Value = IIf(rtfDrilling.SelUnderline, tbrPressed, tbrUnpressed)
End Sub

Private Sub rtfGeoSummary_Change()
    rtfGeoSummary.DataChanged = True
End Sub

Private Sub rtfGeoSummary_Click()
    If rtfGeoSummary.SelLength = 0 Then

        If rtfGeoSummary.SelBold Then
            'chkBIU(0).Value = CHECKED
            tlbGeoSummary.Buttons("btnBold").Value = tbrPressed
        Else
            'chkBIU(0).Value = False
            tlbGeoSummary.Buttons("btnBold").Value = tbrUnpressed
        End If
        If rtfGeoSummary.SelItalic Then
            'chkBIU(1).Value = CHECKED
            tlbGeoSummary.Buttons("btnItalic").Value = tbrPressed
        Else
            'chkBIU(1).Value = False
            tlbGeoSummary.Buttons("btnItalic").Value = tbrUnpressed
        End If
        If rtfGeoSummary.SelUnderline Then
            'chkBIU(2).Value = CHECKED
            tlbGeoSummary.Buttons("btnUnder").Value = tbrPressed
        Else
            'chkBIU(2).Value = False
            tlbGeoSummary.Buttons("btnUnder").Value = tbrUnpressed
        End If
    End If
End Sub


Private Function ValidateWellTab(PrevTab As Integer) As Boolean
Dim i As Integer
Dim sError As String
Dim sNAmes As Variant
    
    On Error GoTo err_handler
    
    sNAmes = Array("Well", "Contract_Operator", _
                    "Field", "Basin", _
                    "Permit/Licence_Number", "State", _
                     "Country")
    ' Test for mandatory fields (0-5,7,8)
    ' Only fields 0, Date(0) and Date(1) and country are mandatory
    'For i = 0 To 0
        If Not (IsValidMandatory(txtWell(0).Text)) Then
            sError = sNAmes(0) & VMANDATORY
            Call MoveToTextBox(txtWell(0))
            GoTo ValidationError
        End If
    'Next i
    sNAmes = Array("Date/Time on Location", _
                   "Spud_Date/Time", _
                   "Date/Time TD Reached", _
                   "Date/Time Finished")
  ' Test for valid dates (0-3). Dates 0 and 1 are mandatory
  ' Dates 2 and 3 can be empty or valid dates.
  '  For i = 0 To 1
  '      If Not (IsDate(mtxtDate(i).Text)) Then
  '          sError = sNAmes(i) & " Field must contain date & time" & vbCr & _
  '                   "Example format:  " & Format(Now(), sDATETIMEFORMAT)
  '          Call MoveToTextBox(mtxtDate(i))
  '          GoTo ValidationError
  '      End If
  '  Next i
  
' Commented out by Jeff Saunders as Brett Warburton has informed me that this check is no longer required
'    For i = 2 To 3
'        If Not IsNull(dtpDate(i)) Then
'            If DateDiff("yyyy", dtpDate(1), dtpDate(i)) > 5 Or DateDiff("y", dtpDate(1), dtpDate(i)) < 0 Then
'                sError = sNAmes(i) & "Date must be within 5 years of the Spud_Date"
'                         dtpDate(i).SetFocus
'                GoTo ValidationError
'            End If
'        End If
'    Next i
    
'   must select a project
    If Len(Trim(dbProjects.Columns(0).Value)) = 0 Then
      sError = "You must select a project."
      dbProjects.SetFocus
      GoTo ValidationError
    End If
    
 '  country is mandatory
    If Len(Trim(dbCountry.Columns(0).Value)) = 0 Then
      sError = "You must select a country."
      dbCountry.SetFocus
      GoTo ValidationError
    End If
    
    
    
    ValidateWellTab = False
    
Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        MsgBox (VERRORMSG & sError)
        ValidateWellTab = True
        
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".ValidateWellTab"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function
  
End Function


Private Function ValidateGeoTab(PrevTab As Integer) As Boolean
Dim i As Integer
Dim sError As String
Dim sNAmes As Variant

    On Error GoTo err_handler
    
    sNAmes = Array("Latitude", "Longitude", _
                    "Easting", "Northing", _
                    "Permanent_Datum", "Location", _
                    "Seismic Reference", "Permanent Datum Elevation", _
                    "Rig KB above Datum", "Rig KT above Datum", _
                    "GL Elevation", "Water Depth", "UTM Zone", "Rig_Name")
    
    ' The validation is done a little differently in
    ' this function.  Each text box is part of a
    ' control array, so we can test each condition
    ' automatically.
   For i = 2 To 3
        If Not (IsValidDouble(txtGeo(i).Text)) Then
            sError = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGeo(i))
            GoTo ValidationError
        End If
    Next i
    For i = 7 To 12
        If Not (IsValidDouble(txtGeo(i).Text)) Then
            sError = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtGeo(i))
            GoTo ValidationError
        End If
    Next i
    
    ValidateGeoTab = False
    
Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        
        MsgBox (VERRORMSG & sError)
        ValidateGeoTab = True
        
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".ValidateGeoTab"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function

End Function


Private Function ValidateObjTab(PrevTab As Integer) As Boolean
Dim i As Integer
Dim sError As String
Dim sNAmes As Variant
    
    On Error GoTo err_handler
    
    sNAmes = Array("Well Designation", "Primary_Objectives", _
                    "Secondary_Objectives", "Play_Type", _
                    "Planned_TD", "Planned_TVDSS", _
                    "Plugback_TD_MD", "Post_Drill_TD", _
                    "Post_Drill_TVDSS", "StatusID")
    For i = 4 To 8
        If Not (IsValidDouble(txtObj(i).Text)) Then
            sError = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtObj(i))
            GoTo ValidationError
        End If
    Next

    
    ValidateObjTab = False
    
    Exit Function
    
ValidationError:
        ' A validation error has occurred
        tabwell.Tab = PrevTab
        MsgBox (VERRORMSG & sError)
        ValidateObjTab = True
        
        
exit_function:
    Exit Function
    
err_handler:
    ThisModule = Me.Name & ".ValidateObjTab"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_function

End Function


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If
End Sub


Private Sub rtfGeoSummary_GotFocus()
    tabwell.Tab = 3
    If rtfGeoSummary.Text = "" Then
        rtfGeoSummary.Font.Name = "Arial"
        rtfGeoSummary.Font.Size = "11"
    End If

End Sub


Private Sub rtfGeoSummary_SelChange()
   tlbGeoSummary.Buttons("btnBold").Value = IIf(rtfGeoSummary.SelBold, tbrPressed, tbrUnpressed)
   tlbGeoSummary.Buttons("btnItalic").Value = IIf(rtfGeoSummary.SelItalic, tbrPressed, tbrUnpressed)
   tlbGeoSummary.Buttons("btnUnder").Value = IIf(rtfGeoSummary.SelUnderline, tbrPressed, tbrUnpressed)
End Sub

Private Sub tabwell_Click(PreviousTab As Integer)
Dim aButton As MSComctlLib.Button
Dim bEnabled As Boolean
Dim bTabGeo As Boolean
Dim bTabDrill As Boolean

    dbService.Visible = False

    bTabGeo = (tabwell.Tab = 3)
    bTabDrill = (tabwell.Tab = 4)
    bEnabled = (bTabGeo Or bTabDrill) And bWriteOK
    
    'If bEnabled = True Then
    '    CoolBar1.Visible = True
    '    tlbGeoSummary.Visible = True
    'Else
    '    tlbGeoSummary.Visible = False
    '    CoolBar1.Visible = False
    'End If
    
   For Each aButton In tlbGeoSummary.Buttons
      If aButton.Key <> "btnCut" Then
         If aButton.Key = "btnRefresh" Then
            aButton.Enabled = True
            'aButton.value = True
         Else
            aButton.Enabled = bEnabled
            If bTabGeo Or bTabDrill Then
               'Enable Save and Copy
               If aButton.Key = "btnSaveFile" Or aButton.Key = "btnCopy" Then
                  aButton.Enabled = True
               End If
            End If
         End If
         
      Else
         aButton.Enabled = False
         aButton.Value = False
      End If
   Next
    
    If bTabDrill Then
        rtfDrilling.Visible = True
        'rtfDrilling.Enabled = bWriteOK
        rtfDrilling.ZOrder 0
    
        Call rtfdrilling_Click
        If bWriteOK Then
            rtfDrilling.SetFocus
        End If
    Else
        rtfDrilling.Visible = False
        'rtfDrilling.Enabled = bWriteOK
    End If

    If bTabGeo Then
        rtfGeoSummary.Visible = True
        'rtfGeoSummary.Enabled = bWriteOK
        rtfGeoSummary.ZOrder
    
        Call rtfGeoSummary_Click
        If bWriteOK Then
            rtfGeoSummary.SetFocus
        End If
    Else
        rtfGeoSummary.Visible = False
        'rtfGeoSummary.Enabled = bWriteOK
    End If
End Sub












Private Sub tbrInterpolateLoggerTD_ButtonClick(ByVal Button As MSComctlLib.Button)
'ARS-20120828
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim dblRigRT As Double
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtObj(9).Text) Then
      GoTo exit_sub
   End If
   
   If IsNumeric(txtGeo(9).Text) Then
      dblRigRT = val(txtGeo(9).Text)
   End If
   
   dblMD = txtObj(9).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtObj(10).Text = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolatePlannedTD_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim dblRigRT As Double
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtObj(4).Text) Then
      GoTo exit_sub
   End If
   
   If IsNumeric(txtGeo(9).Text) Then
      dblRigRT = val(txtGeo(9).Text)
   End If
   
   dblMD = txtObj(4).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtObj(5).Text = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolatePostDrillTD_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Dim dblRigRT As Double
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtObj(7).Text) Then
      GoTo exit_sub
   End If
   
   If IsNumeric(txtGeo(9).Text) Then
      dblRigRT = val(txtGeo(9).Text)
   End If
   
   dblMD = txtObj(7).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtObj(8).Text = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tdbgEllipsoid_Click()
    dbService.Visible = False
End Sub

Private Sub tdbgEllipsoid_ComboSelect(ByVal ColIndex As Integer)
   Dim nRow As Long
   
   nRow = tddEllipsoid.SelectedItem
   If nRow >= 0 Then
      xDatum(1, 0) = xSpheroid(nRow, 4)
      xDatum(1, 1) = xSpheroid(nRow, 5)
      xDatum(1, 2) = xSpheroid(nRow, 2)
      xDatum(1, 3) = xSpheroid(nRow, 3)
      xDatum(1, 4) = xSpheroid(nRow, 0)
      xDatum(1, 5) = xSpheroid(nRow, 1)
   End If
   
   Set tdbgEllipsoid.Array = xDatum
   tdbgEllipsoid.ReBind
   
End Sub






Private Sub tdbgEllipsoid_Validate(Cancel As Boolean)
  CheckGeo
End Sub

Private Sub tlbGeoSummary_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim aRTFCtrl As RichTextBox

    On Error GoTo err_handler
    
    If tabwell.Tab = 3 Then
        Set aRTFCtrl = rtfGeoSummary
    Else
        Set aRTFCtrl = rtfDrilling
    End If
    
    Select Case Button.Key
    Case "btnOpenFile"
        ' Declare a string variable to hold the file name.
        ' Then invoke the ShowOpen method to show
        ' the dialog box. Set the variable to the Filename
        ' property. Finally, load the RichTextBox control.
        Dim strOpen As String
        dlgCommon.ShowOpen
        strOpen = dlgCommon.FileName
        
        aRTFCtrl.LoadFile strOpen, rtfRTF
    
    Case "btnSaveFile"
        dlgCommon.ShowSave
        aRTFCtrl.SaveFile dlgCommon.FileName, rtfRTF
        
    Case "btnCut"
        Clipboard.Clear
        Clipboard.SetText Screen.ActiveControl.SelText
    
    Case "btnCopy"
        Clipboard.Clear
        Clipboard.SetText Screen.ActiveControl.SelText
    
    Case "btnPaste"
        Screen.ActiveControl.SelText = Clipboard.GetText()
    
    Case "btnPrint"
        dlgCommon.Flags = cdlPDReturnDC + cdlPDNoPageNums
        
        If aRTFCtrl.SelLength = 0 Then
            dlgCommon.Flags = dlgCommon.Flags + cdlPDAllPages
        Else
            dlgCommon.Flags = dlgCommon.Flags + cdlPDSelection
        End If
        dlgCommon.ShowPrinter
        Printer.Print ""
        aRTFCtrl.SelPrint dlgCommon.hDC
    
    Case "btnBold"
        If aRTFCtrl.SelBold = False Then
            aRTFCtrl.SelBold = True
        Else
            aRTFCtrl.SelBold = False
        End If
    
    Case "btnItalic"
        If aRTFCtrl.SelItalic = False Then
            aRTFCtrl.SelItalic = True   'rtfGeoSummary.SetFocus
        Else
            aRTFCtrl.SelItalic = False  'rtfGeoSummary.SetFocus
        End If
        
    Case "btnUnder"
        If aRTFCtrl.SelUnderline = False Then
            aRTFCtrl.SelUnderline = True
        Else
            aRTFCtrl.SelUnderline = False
        End If
    
    Case "btnFont"
        'ARS-20120811
        With CommonDialog1
            .Flags = cdlCFBoth Or cdlCFEffects 'cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
            
            .FontName = aRTFCtrl.SelFontName & ""
            If (IsNull(aRTFCtrl.SelFontSize) = False) Then
              .FontSize = aRTFCtrl.SelFontSize
            End If
            .FontStrikethru = IIf(IsNull(aRTFCtrl.SelStrikeThru), False, aRTFCtrl.SelStrikeThru)
            .FontUnderline = IIf(IsNull(aRTFCtrl.SelUnderline), False, aRTFCtrl.SelUnderline)
            .FontBold = IIf(IsNull(aRTFCtrl.SelBold), False, aRTFCtrl.SelBold)
            .FontItalic = IIf(IsNull(aRTFCtrl.SelItalic), False, aRTFCtrl.SelItalic)
            .Color = IIf(IsNull(aRTFCtrl.SelColor), vbBlack, aRTFCtrl.SelColor)
            
            
            On Error GoTo ErrorTrap
            'This is the only way to get the Cancel Button action.
            .CancelError = True
            .ShowFont
            On Error GoTo 0
            
            aRTFCtrl.SelFontName = .FontName
            aRTFCtrl.SelFontSize = .FontSize
            aRTFCtrl.SelStrikeThru = .FontStrikethru
            aRTFCtrl.SelUnderline = .FontUnderline
            aRTFCtrl.SelBold = .FontBold
            aRTFCtrl.SelItalic = .FontItalic
            aRTFCtrl.SelColor = .Color
         End With
      
         If tabwell.Tab = 3 Then
            Call rtfGeoSummary_SelChange
         Else
            Call rtfDrilling_SelChange
         End If
    
    Case "btnRefresh"
      Form_Load
      
ErrorTrap:
            On Error GoTo 0
            
    End Select
    
        
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".tlbGeoSummary_ButtonClick"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
      
End Sub


Private Sub txtAFE_Amount_GotFocus()
   'txtAFE_Amount.Visible = False
   'mskAFE_Amount.ZOrder
   'mskAFE_Amount.SetFocus
End Sub

Private Sub txtAvgDailyCost_GotFocus()
    Call SelectText(txtAvgDailyCost)
End Sub


Private Sub txtCostCode_GotFocus()
    Call SelectText(txtCostCode)
End Sub


Private Sub txtCostCode_KeyPress(KeyAscii As Integer)
   
   Select Case KeyAscii
   ' reset field to original value
   ' Case 27
       '
     Case 13
       SendKeys "{TAB}"
     Case Else
   '   Perform length truncation if necessary
       'Call TruncateField(txtCostCode, 25)
   End Select
   
End Sub





Private Sub txtGeo_Click(index As Integer)
  dbService.Visible = False
End Sub

Private Sub txtGeo_KeyPress(index As Integer, KeyAscii As Integer)

    Select Case KeyAscii
  '   reset field to original value
  '   Case 27
        '
      Case 13
        SendKeys "{TAB}"
      Case Else
      ' Perform length truncation if necessary
      ' Maximum field length in iLength
      ' Dim iLength As Variant
      ' iLength = Array(25, 25, 15, 15, 50, 50, 50, 25, 8, 12, 12, 12)
      ' Call TruncateField(txtGeo(Index), iLength(Index) - 1)
    End Select
    
End Sub


Private Sub txtGeo_Validate(index As Integer, Cancel As Boolean)
  
   If (Not bWriteOK) Then
      Exit Sub
   End If
   
  If Len(Trim(txtGeo(index))) = 0 Then
    txtGeo(index) = ""
    Cancel = False
    CheckGeo
    Exit Sub
  End If
  
  If index > 1 And index < 14 And index <> 12 Then GoTo CheckEN
  
  
  
  If index = 12 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a number between 1 and 60", vbOKOnly, "Input Error"
      Cancel = True
    Else
      If txtGeo(index) >= 60 Or txtGeo(index) < 1 Then
         If Current.Project.UTMZone Then
            MsgBox "Expected a number between 1 and 60", vbOKOnly, "Input Error"
            Cancel = True
         End If
      End If
    End If
  ElseIf Not IsNumeric(txtGeo(index)) Then
    MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
    Cancel = True
  Else
    Select Case index
      Case 0, 1, 20, 23
         If Abs(val(txtGeo(index).Text)) > 180 Then
           MsgBox "Expected a value between -180 and 180", vbOKOnly, "Input Error"
           Cancel = True
         End If
         
         If index = 0 Then
            If val(txtGeo(index).Text) < 0 Then
              cboHemi.ListIndex = 1
              Cancel = False
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboHemi.ListIndex = 0
            End If
         End If
         
         If index = 1 Then
            If val(txtGeo(index).Text) < 0 Then
              cboMeri.ListIndex = 1
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboMeri.ListIndex = 0
            End If
         End If
        
         'Bottom Hole location
         If index = 20 Then
            If val(txtGeo(index).Text) < 0 Then
              cboHemiBottom.ListIndex = 1
              Cancel = False
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboHemiBottom.ListIndex = 0
            End If
         End If
         
         If index = 23 Then
            If val(txtGeo(index).Text) < 0 Then
              cboMeriBottom.ListIndex = 1
              txtGeo(index).Text = CStr(Abs(val(txtGeo(index).Text)))
            ElseIf val(txtGeo(index).Text) >= 0 And Left(Trim(txtGeo(index).Text), 1) = "+" Then
              cboMeriBottom.ListIndex = 0
            End If
        End If
        
      'Min/Sec
      Case 14 To 17, 21, 22, 24, 25     '21,22,24,25 - Bottom Hole
         If txtGeo(index) >= 60 Or txtGeo(index) < 0 Then
           MsgBox "Expected a value >= 0 and < 60", vbOKOnly, "Input Error"
           Cancel = True
         End If
    
    End Select
  End If
  
CheckEN:
  If index = 2 Or index = 3 Or index = 4 Or index = 5 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
      Cancel = True
    Else
      Select Case index
        Case 3
          If txtGeo(index) < 0 Then
            cboNHemi.ListIndex = 1
            Cancel = False
            txtGeo(index) = Abs(txtGeo(index))
          ElseIf txtGeo(index) >= 0 And Left(Trim(txtGeo(index)), 1) = "+" Then
            cboNHemi.ListIndex = 0
          End If
        Case 2
          If txtGeo(index) < 0 Then
            MsgBox "Expected a value >= 0", vbOKOnly, "Input Error"
            Cancel = True
          End If
        
        Case 5
          If txtGeo(index) < 0 Then
            cboNHemi.ListIndex = 1
            Cancel = False
            txtGeo(index) = Abs(txtGeo(index))
          ElseIf txtGeo(index) >= 0 And Left(Trim(txtGeo(index)), 1) = "+" Then
            'cboNHemi.ListIndex = 0
          End If
        Case 4
          If txtGeo(index) < 0 Then
            MsgBox "Expected a value >= 0", vbOKOnly, "Input Error"
            Cancel = True
          End If
      End Select
    End If
  End If
  
' test if coordinate conversion buttons can be enabled
  CheckGeo
    
    
' validate elevations
  If index >= 7 And index <= 11 Then
    If Not IsNumeric(txtGeo(index)) Then
      MsgBox "Expected a number", vbOKOnly, "Input Error"
      Cancel = True
    End If
  End If
    
  
End Sub

Private Sub txtObj_GotFocus(index As Integer)
    Dim i As Integer
    
    On Error Resume Next
    i = index
    tabwell.Tab = 2
    Call SelectText(txtObj(i))
    
End Sub


Private Sub txtObj_KeyPress(index As Integer, KeyAscii As Integer)
   
   On Error Resume Next
   
   Select Case KeyAscii
  '   reset field to original value
  '   Case 27
        '
      Case 13
        SendKeys "{TAB}"
      Case Else
      ' Perform length truncation if necessary
      ' Maximum field length in iLength
      ' Dim iLength As Variant
      ' iLength = Array(25, 25, 15, 15, 50, 50, 50, 25, 8, 12, 12, 12)
      ' Call TruncateField(txtGeo(Index), iLength(Index) - 1)
   End Select
   
End Sub


Private Sub txtTotalDaysOnLocation_GotFocus()
    Call SelectText(txtTotalDaysOnLocation)
End Sub


Private Sub txtTotalWellCost_GotFocus()
    Call SelectText(txtTotalWellCost)
End Sub


Private Sub txtWell_Change(index As Integer)
    
    If index = 10 Then 'Platform
        cmdPlatforms.Enabled = Trim$(txtWell(10).Text) <> ""
    End If
    
End Sub

Private Sub txtWell_GotFocus(index As Integer)
Dim i As Integer
    
    On Error Resume Next
    i = index
    
' BUGFIX : stops VB appending numerous spaces
     '          to the end of the well field
    If index = 0 Then
        txtWell(0).Text = Trim(txtWell(0).Text)
    End If
    tabwell.Tab = 0
    Call SelectText(txtWell(i))
    
End Sub


Private Sub txtWell_KeyPress(index As Integer, KeyAscii As Integer)
Dim iLength As Variant
Dim iCursor As Integer
    
    On Error Resume Next
    ' Perform length truncation if necessary
    ' Maximum field length in iLength
    
    Select Case KeyAscii
  '   reset fields to original value
  '   Case 27
      '
      Case 13
        SendKeys "{TAB}"
      Case Else
        iLength = Array(50, 50, 50, 50, 50, 50, 50, 12, 12, 12, 12)
    '   Call TruncateField(txtWell(Index), iLength(Index) - 1)
        Select Case index
          Case 1 To 4, 5, 6
    '       KeyAscii = Asc(UCase(Chr$(KeyAscii)))
        End Select
    End Select
       
End Sub


'Private Sub ValidateGeoSumTab()
'On Error Resume Next
'If Not (Len(rtfGeoSummary.Text) > 0) Then
'    rtfGeoSummary.Text = "<None>"
'End If
'
'End Sub


'Private Sub ValidateDrillSumTab()
'On Error Resume Next
'    If Not (Len(rtfdrilling.Text) > 0) Then
'        rtfdrilling.Text = "<None>"
'    End If
'End Sub

'Private Function db_Load_Projects() As ADODB.Recordset
Private Sub db_Load_Projects()
'==============================================================================
'Description: Load Projects from the database
'
'Date             Programmer     Comments
'29/07/2003       Wei Nang       Initial Creation
'==============================================================================
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

Dim cItem As TrueDBGrid80.ValueItem

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSql = "Select Project_ID, Project_Name " _
         & "From Well_Projects " _
         & "order by Project_Name"
  
'   RWEB_Open
'   Set rs_Recordset = Nothing
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close

   'YFC 20240108 Update Methode GetDisconnectedRecordset
   Set rs_Recordset = New ADODB.Recordset
   Set rs_Recordset = GetDisconnectedRecordset(sSql)

    InitGridCombo dbProjects
    dbProjects.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs_Recordset.MoveFirst
    Do While Not rs_Recordset.EOF
        cItem.Value = rs_Recordset!project_id
        cItem.DisplayValue = rs_Recordset!Project_Name
        dbProjects.Columns(0).ValueItems.Add cItem
        rs_Recordset.MoveNext
    Loop

    Set xProject = New XArrayDB
    xProject.ReDim 0, 0, 0, 0
        
    'Current project
    dbProjects.Columns(0).DefaultValue = Current.Project.ID
    sSelectedProject = Current.Project.ID
    If Not IsNull(rs_WDS.Fields("Project_Id")) And dbProjects.Columns(0).ValueItems.Count > 0 Then
        xProject(0, 0) = rs_WDS.Fields("Project_Id")
    Else
        If Trim$(Current.Project.ID) <> "" Then
            xProject(0, 0) = Current.Project.ID
        End If
    End If
    
    
    
   Set dbProjects.Array = xProject
    dbProjects.ReBind

   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub


Private Sub db_Load_Slot(psSlot_ID As String, psMode As String)
'==============================================================================
'Description: Load Slot info for the Well.
'
'Returns:
'
'Date             Programmer     Comments
'01/09/2003       Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lblnDiffLocationData As Boolean
Dim lblnTransferData As Boolean
Dim li_Return As Integer
Dim sSql As String

Const dflt_Datum_Id = 65
Const dflt_Ellipsoid_Id = 12

On Error GoTo err_handler

   'Clear Recordset if it is already set
   Set lrs_Recordset = Nothing
   
  
   sSql = "SELECT P.Platform_ID, P.Platform_Name, P.Platform_Code, P.Platform_Size, " _
      & " P.Block_No, P.Country_ID, P.Water_Depth, P.Total_Slots, P.Primary_Slot_ID, " _
      & " PS.slot_ID, PS.Slot_Name, PS.Slot_Number, PS.Offset_X, PS.Offset_Y, " _
      & " PS.Primary_Slot , PS.Slot_Type, PS.Northing, PS.Easting, " _
      & " PS.Lat_Deg, PS.Lat_Min, PS.Lat_Sec, PS.Long_Deg, PS.Long_Min, PS.Long_Sec, " _
      & " PS.Ref_Geoid_ID, PS.Ref_Speroid_ID, PS.Central_Meridian, PS.UTM_Zone " _
      & " FROM  Platforms P INNER JOIN Platform_Slots PS on P.Platform_ID = PS.Platform_ID " _
      & " WHERE PS.slot_ID = " & SqlChar(psSlot_ID) _
      '& " ORDER BY a.Platform_Name, b.Slot_Number"
  
'   RWEB_Open
'   Set lrs_Recordset = Nothing
'   Set lrs_Recordset = New ADODB.Recordset
'   lrs_Recordset.CursorLocation = adUseClient
'   lrs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   'lrs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
'   Set lrs_Recordset.ActiveConnection = Nothing
'   RWEB_Close

   'YFC 20240108 Update Methode GetDisconnectedRecordset
   Set lrs_Recordset = New ADODB.Recordset
   Set lrs_Recordset = GetDisconnectedRecordset(sSql)

   
   'Set db_Load_Slot = lrs_Recordset.Clone
   
   txtWell(10).Text = lrs_Recordset.Fields("Platform_Name").Value & " / Slot-" & lrs_Recordset.Fields("Slot_Number").Value & " - " & lrs_Recordset.Fields("Slot_Name").Value
   txtWell(10).Tag = lrs_Recordset.Fields("Slot_ID").Value

   lblnDiffLocationData = False
   Select Case LCase(psMode)
   
      Case PlatformSlot_1 'syncdata
         'is slot data different from well data?
         If Not (IsNull(rs_WDS.Fields("Lat_Deg").Value) And IsNull(lrs_Recordset.Fields("Lat_Deg").Value)) Then
            If IsNull(rs_WDS.Fields("Lat_Deg").Value) Or IsNull(lrs_Recordset.Fields("Lat_Deg").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Lat_Deg").Value <> lrs_Recordset.Fields("Lat_Deg").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Long_Deg").Value) And IsNull(lrs_Recordset.Fields("Long_Deg").Value)) Then
            If IsNull(rs_WDS.Fields("Long_Deg").Value) Or IsNull(lrs_Recordset.Fields("Long_Deg").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Long_Deg").Value <> lrs_Recordset.Fields("Long_Deg").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Lat_Min").Value) And IsNull(lrs_Recordset.Fields("Lat_Min").Value)) Then
            If IsNull(rs_WDS.Fields("Lat_Min").Value) Or IsNull(lrs_Recordset.Fields("Lat_Min").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Lat_Min").Value <> lrs_Recordset.Fields("Lat_Min").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Long_Min").Value) And IsNull(lrs_Recordset.Fields("Long_Min").Value)) Then
            If IsNull(rs_WDS.Fields("Long_Min").Value) Or IsNull(lrs_Recordset.Fields("Long_Min").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Long_Min").Value <> lrs_Recordset.Fields("Long_Min").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Lat_Sec").Value) And IsNull(lrs_Recordset.Fields("Lat_Sec").Value)) Then
            If IsNull(rs_WDS.Fields("Lat_Sec").Value) Or IsNull(lrs_Recordset.Fields("Lat_Sec").Value) Then
               lblnDiffLocationData = True
            ElseIf Format(rs_WDS.Fields("Lat_Sec").Value, "#.00000") <> Format(lrs_Recordset.Fields("Lat_Sec").Value, "#.00000") Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Long_Sec").Value) And IsNull(lrs_Recordset.Fields("Long_Sec").Value)) Then
            If IsNull(rs_WDS.Fields("Long_Sec").Value) Or IsNull(lrs_Recordset.Fields("Long_Sec").Value) Then
               lblnDiffLocationData = True
            ElseIf Format(rs_WDS.Fields("Long_Sec").Value, "#.00000") <> Format(lrs_Recordset.Fields("Long_Sec").Value, "#.00000") Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Easting").Value) And IsNull(lrs_Recordset.Fields("Easting").Value)) Then
            If IsNull(rs_WDS.Fields("Easting").Value) Or IsNull(lrs_Recordset.Fields("Easting").Value) Then
               lblnDiffLocationData = True
            ElseIf Format(rs_WDS.Fields("Easting").Value, "#.000") <> Format(lrs_Recordset.Fields("Easting").Value, "#.000") Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Northing").Value) And IsNull(lrs_Recordset.Fields("Northing").Value)) Then
            If IsNull(rs_WDS.Fields("Northing").Value) Or IsNull(lrs_Recordset.Fields("Northing").Value) Then
               lblnDiffLocationData = True
            ElseIf Format(rs_WDS.Fields("Northing").Value, "#.000") <> Format(lrs_Recordset.Fields("Northing").Value, "#.000") Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("UTM_Zone").Value) And IsNull(lrs_Recordset.Fields("UTM_Zone").Value)) Then
            If IsNull(rs_WDS.Fields("UTM_Zone").Value) Or IsNull(lrs_Recordset.Fields("UTM_Zone").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("UTM_Zone").Value <> lrs_Recordset.Fields("UTM_Zone").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Ellipsoid_Id").Value) And IsNull(lrs_Recordset.Fields("Ref_Speroid_ID").Value)) Then
            If IsNull(rs_WDS.Fields("Ellipsoid_Id").Value) Or IsNull(lrs_Recordset.Fields("Ref_Speroid_ID").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Ellipsoid_Id").Value <> lrs_Recordset.Fields("Ref_Speroid_ID").Value Then
               lblnDiffLocationData = True
            End If
         ElseIf Not (IsNull(rs_WDS.Fields("Datum_Id").Value) And IsNull(lrs_Recordset.Fields("Ref_Geoid_ID").Value)) Then
            If IsNull(rs_WDS.Fields("Datum_Id").Value) Or IsNull(lrs_Recordset.Fields("Ref_Geoid_ID").Value) Then
               lblnDiffLocationData = True
            ElseIf rs_WDS.Fields("Datum_Id").Value <> lrs_Recordset.Fields("Ref_Geoid_ID").Value Then
               lblnDiffLocationData = True
            End If
         End If
         
         If lblnDiffLocationData = True Then
            li_Return = MsgBox("Difference in slot location details detected.  Do you want to synchronise the well " & vbNewLine & "location detail with the designated slot. ", vbYesNo + vbExclamation, "Synchronise Location Data")
            If li_Return = vbYes Then
               lblnTransferData = True
            Else
               lblnTransferData = False
            End If
         End If
         
      Case PlatformSlot_2 'slotdata
         lblnTransferData = True
   
   End Select
   
   If lblnTransferData = True Then
      
      If Not IsNull(lrs_Recordset.Fields("Water_Depth").Value) Then
         txtGeo(11).Text = Format$(cu.getX("Well_Table", "Water_Depth", lrs_Recordset.Fields("Water_Depth").Value), "#.00")
      Else
         txtGeo(11).Text = ""
      End If
    'txtGeo(11).Tag = txtGeo(11).Text
      
      txtGeo(0) = IIf(IsNull(lrs_Recordset.Fields("Lat_Deg")), "", Abs(lrs_Recordset.Fields("Lat_Deg")))
       
       If Not IsNull(lrs_Recordset.Fields("Lat_Deg")) Then
         If lrs_Recordset.Fields("Lat_Deg") < 0 Then
           cboHemi.ListIndex = 1
         Else
           cboHemi.ListIndex = 0
         End If
       Else
         cboHemi.ListIndex = -1
       End If
      
       txtGeo(1) = IIf(IsNull(lrs_Recordset.Fields("Long_Deg")), "", Abs(lrs_Recordset.Fields("Long_Deg")))
       If Not IsNull(lrs_Recordset.Fields("Long_Deg")) Then
         If lrs_Recordset.Fields("Long_Deg") < 0 Then
           cboMeri.ListIndex = 1
         Else
           cboMeri.ListIndex = 0
         End If
       Else
         cboMeri.ListIndex = -1
       End If
      
       txtGeo(3) = IIf(IsNull(lrs_Recordset.Fields("Northing")), "", _
         Format(Abs(lrs_Recordset.Fields("Northing")), "#.000"))
       If Not IsNull(lrs_Recordset.Fields("Northing")) Then
         If lrs_Recordset.Fields("Northing") < 0 Then
           cboNHemi.ListIndex = 1
         Else
           cboNHemi.ListIndex = 0
         End If
       Else
         cboNHemi.ListIndex = -1
       End If
      
       txtGeo(15) = IIf(IsNull(lrs_Recordset.Fields("Lat_Min")), "", lrs_Recordset.Fields("Lat_Min"))
       txtGeo(17) = IIf(IsNull(lrs_Recordset.Fields("Lat_Sec")), "", _
           Format(lrs_Recordset.Fields("Lat_Sec"), "#.00000"))
         
       txtGeo(14) = IIf(IsNull(lrs_Recordset.Fields("Long_Min")), "", lrs_Recordset.Fields("Long_Min"))
       txtGeo(16) = IIf(IsNull(lrs_Recordset.Fields("Long_Sec")), "", _
           Format(lrs_Recordset.Fields("Long_Sec"), "#.00000"))
         
       txtGeo(2) = IIf(IsNull(lrs_Recordset.Fields("Easting")), "", _
           Format(lrs_Recordset.Fields("Easting"), "#.000"))
       
       txtGeo(12) = IIf(IsNull(lrs_Recordset.Fields("UTM_Zone")), "", lrs_Recordset.Fields("UTM_Zone"))
       
       If IsNull(lrs_Recordset.Fields("Ref_Speroid_ID").Value) Or IsNull(lrs_Recordset.Fields("Ref_Geoid_ID").Value) Then
         GetGeodeticDatum dflt_Ellipsoid_Id, dflt_Datum_Id
       Else
         GetGeodeticDatum lrs_Recordset.Fields("Ref_Speroid_ID").Value, lrs_Recordset.Fields("Ref_Geoid_ID").Value
       End If
       
   End If
   
exit_function:
   RWEB_Close
   ReleaseObject lrs_Recordset
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".db_Load_Slot"
   Resume exit_function

End Sub

Private Sub txtWell_Validate(index As Integer, Cancel As Boolean)
   Select Case index
   
      Case 10
         If Len(txtWell(index).Text) = 0 Then
            txtWell(index).Tag = ""
         End If
   End Select
   
End Sub

Private Sub GetGeodeticDatum(pvar_Ref_Speroid_ID As VariantTypeConstants, pvar_Ref_Geoid_ID As VariantTypeConstants)
'==============================================================================
'Description: Get the current geodetic datum
'
'Date             Programmer     Comments
'25/08/2003       Wei Nang       Initial Creation
'==============================================================================
Dim i As Integer
Dim lvar_Ellipsoid_Id As VariantTypeConstants
Dim lvar_Datum_Id As VariantTypeConstants

On Error GoTo err_handler
    
'   set defaults for current spheroid
    lvar_Ellipsoid_Id = pvar_Ref_Speroid_ID
    lvar_Datum_Id = pvar_Ref_Geoid_ID
    
    Set xDatum = New XArrayDB
    xDatum.ReDim 1, 1, 0, 5
        
    If Not IsNull(lvar_Ellipsoid_Id) And Not IsNull(lvar_Datum_Id) Then
      i = 0
      If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
         i = xSpheroid.Find(0, 0, CStr(lvar_Ellipsoid_Id))
      Else
         i = xSpheroid.Find(0, 0, lvar_Ellipsoid_Id)
      End If
      If i >= 0 Then
         xDatum(1, 0) = xSpheroid(i, 4)
         If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            i = xSpheroid.Find(i, 1, CStr(lvar_Datum_Id))
         Else
            i = xSpheroid.Find(i, 1, lvar_Datum_Id)
         End If
         If i >= 0 Then
            xDatum(1, 1) = xSpheroid(i, 5)
            xDatum(1, 2) = xSpheroid(i, 2)
            xDatum(1, 3) = xSpheroid(i, 3)
            xDatum(1, 4) = xSpheroid(i, 0)
            xDatum(1, 5) = xSpheroid(i, 1)
         End If
      End If
    End If

    Set tdbgEllipsoid.Array = xDatum
    tdbgEllipsoid.ReBind
   
exit_sub:
   Exit Sub
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".getGeodeticDatum"
    Resume exit_sub

End Sub


Private Sub txtWellType_GotFocus()
    Call SelectText(txtWellType)

End Sub

'AS-20150819
Private Sub CheckZone()




   If Not Current.Project.UTMZone Then
      If Not bWellLinkedToSlot Then    'Local Grid + No Slot
         
         txtGeo(12).Locked = True 'UTM Zone
         cboNHemi.Locked = True
         cmdGeo2Utm.Enabled = False
         cmdUtm2Geo.Enabled = False
         
         txtGeo(0).Locked = False   'Lat Deg
         txtGeo(15).Locked = False  'Lat Min
         txtGeo(17).Locked = False  'Lat Sec
         cboHemi.Locked = False
         
         txtGeo(0).Locked = False   'Long Deg
         txtGeo(14).Locked = False  'Long Min
         txtGeo(16).Locked = False  'Long Sec
         cboMeri.Locked = False
         
         txtGeo(2).Locked = False   'Easting
         txtGeo(3).Locked = False   'Northing
         
      Else 'Local Grid + Slot
      
         txtGeo(12).Locked = True 'UTM Zone
         cboNHemi.Locked = True
         cmdGeo2Utm.Enabled = True And Current.Project.UTMZone
         cmdUtm2Geo.Enabled = True And Current.Project.UTMZone
         
         txtGeo(0).Locked = True   'Lat Deg
         txtGeo(15).Locked = True  'Lat Min
         txtGeo(17).Locked = True  'Lat Sec
         cboHemi.Locked = True
         
         txtGeo(0).Locked = True   'Long Deg
         txtGeo(14).Locked = True  'Long Min
         txtGeo(16).Locked = True  'Long Sec
         cboMeri.Locked = True
         
         txtGeo(2).Locked = True   'Easting
         txtGeo(3).Locked = True   'Northing
      
      End If
   Else
      'old behaviour
   End If
End Sub
