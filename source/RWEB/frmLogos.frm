VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLogos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Company Logo"
   ClientHeight    =   4650
   ClientLeft      =   1095
   ClientTop       =   330
   ClientWidth     =   7395
   HelpContextID   =   59
   Icon            =   "frmLogos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4650
   ScaleWidth      =   7395
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   120
      TabIndex        =   15
      Top             =   3585
      Width           =   7230
      Begin VB.Label Label1 
         Caption         =   "Recommended size for logo image is 250 x 100 pixels in BMP format"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   75
         Width           =   6810
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   135
      TabIndex        =   13
      Top             =   4080
      Width           =   1215
   End
   Begin VB.TextBox txtFields 
      Height          =   315
      Index           =   0
      Left            =   990
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   4455
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   420
      Left            =   5970
      TabIndex        =   14
      Top             =   4080
      Width           =   1245
   End
   Begin VB.TextBox txtFields 
      Height          =   315
      Index           =   14
      Left            =   990
      TabIndex        =   4
      Top             =   480
      Width           =   4455
   End
   Begin MSComDlg.CommonDialog dlgOpen 
      Left            =   7230
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin VB.CommandButton cmdGetLogo 
      Caption         =   "Logo..."
      Height          =   330
      Index           =   1
      Left            =   5580
      TabIndex        =   2
      Top             =   120
      Width           =   765
   End
   Begin VB.PictureBox picLogo2Container 
      AutoSize        =   -1  'True
      Height          =   2400
      Left            =   5580
      ScaleHeight     =   2340
      ScaleWidth      =   5325
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   1140
      Width           =   5385
      Begin VB.Image imgLogo2 
         Height          =   1125
         Left            =   1860
         Top             =   870
         Width           =   1905
      End
   End
   Begin VB.PictureBox picLogo1 
      AutoSize        =   -1  'True
      Height          =   1155
      Left            =   8130
      ScaleHeight     =   1095
      ScaleWidth      =   1575
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   0
      Width           =   1635
   End
   Begin VB.PictureBox picGrid 
      AutoSize        =   -1  'True
      Height          =   2775
      Left            =   285
      ScaleHeight     =   2715
      ScaleWidth      =   4905
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   4815
      Width           =   4965
      Begin TrueDBGrid80.TDBGrid DataGrid 
         Height          =   2175
         Left            =   0
         TabIndex        =   12
         Top             =   465
         Width           =   4185
         _ExtentX        =   7382
         _ExtentY        =   3836
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0).ScrollBars=   2
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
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
         DataMode        =   2
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         TabAction       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=69,.parent=2,.namedParent=71"
         _StyleDefs(17)  =   "FilterBarStyle:id=72,.parent=1,.namedParent=74"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=70,.parent=69"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=73,.parent=72"
         _StyleDefs(30)  =   "Named:id=29:Normal"
         _StyleDefs(31)  =   ":id=29,.parent=0"
         _StyleDefs(32)  =   "Named:id=30:Heading"
         _StyleDefs(33)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(34)  =   ":id=30,.wraptext=-1"
         _StyleDefs(35)  =   "Named:id=31:Footing"
         _StyleDefs(36)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(37)  =   "Named:id=32:Selected"
         _StyleDefs(38)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(39)  =   "Named:id=33:Caption"
         _StyleDefs(40)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(41)  =   "Named:id=34:HighlightRow"
         _StyleDefs(42)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(43)  =   "Named:id=35:EvenRow"
         _StyleDefs(44)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(45)  =   "Named:id=36:OddRow"
         _StyleDefs(46)  =   ":id=36,.parent=29"
         _StyleDefs(47)  =   "Named:id=71:RecordSelector"
         _StyleDefs(48)  =   ":id=71,.parent=30"
         _StyleDefs(49)  =   "Named:id=74:FilterBar"
         _StyleDefs(50)  =   ":id=74,.parent=29"
         _StyleDefs(51)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A/wAA"
         _StyleDefs(52)  =   "bmp(1):id=1,AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A/wAAAP//////////"
         _StyleDefs(53)  =   "bmp(2):id=1,/////////////////////////wAAAP8A//8A//8A//8A//8A/wAAAP///4SEhISEhISEhISEhISE"
         _StyleDefs(54)  =   "bmp(3):id=1,hISEhISEhP///wAAAP8A//8A//8A//8A//8A/wAAAP//////////////////////////////////"
         _StyleDefs(55)  =   "bmp(4):id=1,/wAAAP8A//8A//8A//8A//8A/wAAAP///4SEhISEhISEhISEhISEhISEhISEhP///wAAAP8A//8A"
         _StyleDefs(56)  =   "bmp(5):id=1,//8A//8A//8A//8A/////////////////////////////////////wAAAISEAISEAISEAISEAISE"
         _StyleDefs(57)  =   "bmp(6):id=1,AISEAP////////////8AAP8AAP///wCEhACEhP///wAAAP8A/4SEAISEAISEAISEAISEAISEAP//"
         _StyleDefs(58)  =   "bmp(7):id=1,//////8AAP8AAP///wCEhACEhP///wAAAP8A//8A/4SEAP///////////4SEAISEAP////8AAP8A"
         _StyleDefs(59)  =   "bmp(8):id=1,AP///wCEhACEhP///wAAAP8A//8A/4SEAISEAISEAISEAISEAISEAP////8AAP8AAP//////////"
         _StyleDefs(60)  =   "bmp(9):id=1,/////wAAAP8A//8A/4SEAP///////////4SEAISEAP///////////////////4SEhISEhAAAAP8A"
         _StyleDefs(61)  =   "bmp(10):id=1,/4SEAISEAISEAISEAISEAISEAP///////////////////////4SEhP///wAAAP8A/4SEAISEAP//"
         _StyleDefs(62)  =   "bmp(11):id=1,/////////4SEAP8A/wAAAAAAAAAAAAAAAAAAAAAAAAAAAP8A//8A/4SEAISEAISEAISEAISEAISE"
         _StyleDefs(63)  =   "bmp(12):id=1,AP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/4SEAP///////////4SEAISEAP8A//8A"
         _StyleDefs(64)  =   "bmp(13):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A/4SEAISEAISEAISEAISEAISEAP8A//8A//8A//8A"
         _StyleDefs(65)  =   "bmp(14):id=1,//8A//8A//8A/w=="
      End
      Begin TrueDBGrid80.TDBGrid DataGridHdr 
         Height          =   2175
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   4185
         _ExtentX        =   7382
         _ExtentY        =   3836
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0).ScrollBars=   2
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   2
         DefColWidth     =   0
         Enabled         =   0   'False
         HeadLines       =   1
         FootLines       =   1
         AllowArrows     =   0   'False
         TabAction       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=69,.parent=2,.namedParent=71"
         _StyleDefs(17)  =   "FilterBarStyle:id=72,.parent=1,.namedParent=74"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=70,.parent=69"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=73,.parent=72"
         _StyleDefs(30)  =   "Named:id=29:Normal"
         _StyleDefs(31)  =   ":id=29,.parent=0"
         _StyleDefs(32)  =   "Named:id=30:Heading"
         _StyleDefs(33)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(34)  =   ":id=30,.wraptext=-1"
         _StyleDefs(35)  =   "Named:id=31:Footing"
         _StyleDefs(36)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(37)  =   "Named:id=32:Selected"
         _StyleDefs(38)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(39)  =   "Named:id=33:Caption"
         _StyleDefs(40)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(41)  =   "Named:id=34:HighlightRow"
         _StyleDefs(42)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(43)  =   "Named:id=35:EvenRow"
         _StyleDefs(44)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(45)  =   "Named:id=36:OddRow"
         _StyleDefs(46)  =   ":id=36,.parent=29"
         _StyleDefs(47)  =   "Named:id=71:RecordSelector"
         _StyleDefs(48)  =   ":id=71,.parent=30"
         _StyleDefs(49)  =   "Named:id=74:FilterBar"
         _StyleDefs(50)  =   ":id=74,.parent=29"
         _StyleDefs(51)  =   "bmp(0):id=1,KAAAABAAAAAQAAAAAQAYAAAAAAAAAwAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A/wAA"
         _StyleDefs(52)  =   "bmp(1):id=1,AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAP8A//8A//8A//8A//8A/wAAAP//////////"
         _StyleDefs(53)  =   "bmp(2):id=1,/////////////////////////wAAAP8A//8A//8A//8A//8A/wAAAP///4SEhISEhISEhISEhISE"
         _StyleDefs(54)  =   "bmp(3):id=1,hISEhISEhP///wAAAP8A//8A//8A//8A//8A/wAAAP//////////////////////////////////"
         _StyleDefs(55)  =   "bmp(4):id=1,/wAAAP8A//8A//8A//8A//8A/wAAAP///4SEhISEhISEhISEhISEhISEhISEhP///wAAAP8A//8A"
         _StyleDefs(56)  =   "bmp(5):id=1,//8A//8A//8A//8A/////////////////////////////////////wAAAISEAISEAISEAISEAISE"
         _StyleDefs(57)  =   "bmp(6):id=1,AISEAP////////////8AAP8AAP///wCEhACEhP///wAAAP8A/4SEAISEAISEAISEAISEAISEAP//"
         _StyleDefs(58)  =   "bmp(7):id=1,//////8AAP8AAP///wCEhACEhP///wAAAP8A//8A/4SEAP///////////4SEAISEAP////8AAP8A"
         _StyleDefs(59)  =   "bmp(8):id=1,AP///wCEhACEhP///wAAAP8A//8A/4SEAISEAISEAISEAISEAISEAP////8AAP8AAP//////////"
         _StyleDefs(60)  =   "bmp(9):id=1,/////wAAAP8A//8A/4SEAP///////////4SEAISEAP///////////////////4SEhISEhAAAAP8A"
         _StyleDefs(61)  =   "bmp(10):id=1,/4SEAISEAISEAISEAISEAISEAP///////////////////////4SEhP///wAAAP8A/4SEAISEAP//"
         _StyleDefs(62)  =   "bmp(11):id=1,/////////4SEAP8A/wAAAAAAAAAAAAAAAAAAAAAAAAAAAP8A//8A/4SEAISEAISEAISEAISEAISE"
         _StyleDefs(63)  =   "bmp(12):id=1,AP8A//8A//8A//8A//8A//8A//8A//8A//8A//8A//8A/4SEAP///////////4SEAISEAP8A//8A"
         _StyleDefs(64)  =   "bmp(13):id=1,//8A//8A//8A//8A//8A//8A//8A//8A//8A/4SEAISEAISEAISEAISEAISEAP8A//8A//8A//8A"
         _StyleDefs(65)  =   "bmp(14):id=1,//8A//8A//8A/w=="
      End
   End
   Begin VB.PictureBox picLogo1Container 
      Height          =   2385
      Left            =   75
      ScaleHeight     =   2325
      ScaleWidth      =   5325
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1140
      Width           =   5385
      Begin VB.Image imgLogo1 
         Height          =   1125
         Left            =   2280
         Top             =   990
         Width           =   1905
      End
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Logo Path"
      Height          =   195
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   150
      Width           =   735
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Comment"
      Height          =   195
      Index           =   14
      Left            =   60
      TabIndex        =   3
      Top             =   510
      Width           =   735
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Page Header"
      Height          =   195
      Index           =   3
      Left            =   5580
      TabIndex        =   8
      Top             =   900
      Width           =   945
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Report Header"
      Height          =   195
      Index           =   2
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   1050
   End
End
Attribute VB_Name = "frmLogos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 59
Option Explicit

Dim rsData As ADODB.Recordset
Attribute rsData.VB_VarHelpID = -1
Dim rsLogo As ADODB.Recordset

Dim mbAddNewFlag As Boolean
Dim mbDataChanged As Boolean


Private Enum ReportColumn
    colReportNameID = 0
    colReportName
    colReportButton
    colLogoID
    colLogo1Top
    colLogo1Left
    colLogo1AspectX
    colLogo1AspectY
    colLogo2Top
    colLogo2Left
    colLogo2AspectX
    colLogo2AspectY
End Enum



Dim sCurLogoID As String
Dim sBlobLogo1 As String
Dim sBlobLogo2 As String


Private Sub btnClose_Click()
Dim bAllOK As Boolean
Dim bInTrans As Boolean
Dim lErr As Long, sErr As String

    On Error GoTo err_handler

    bAllOK = True
    bInTrans = False
    
    If mbDataChanged = True Then
        
        rsLogo!LogoPath = txtFields(0).Text
        rsLogo!LogoObjectComments = txtFields(14).Text
        rsLogo.Update
            
        RWEB_Open
        
        cnRweb.BeginTrans
        bInTrans = True
            
         Set rsLogo.ActiveConnection = cnRweb
         rsLogo.UpdateBatch
         Set rsLogo.ActiveConnection = Nothing
         
         Set rsData.ActiveConnection = cnRweb
         rsData.UpdateBatch
         Set rsData.ActiveConnection = Nothing
        
        cnRweb.CommitTrans
        bInTrans = False
        mbDataChanged = False
    End If
    
exit_sub:
    bInTrans = False
    If Not (rsData.ActiveConnection Is Nothing) Then
        Set rsData.ActiveConnection = Nothing
    End If
    If Not (rsLogo.ActiveConnection Is Nothing) Then
        Set rsLogo.ActiveConnection = Nothing
    End If
   RWEB_Close
    
    If bAllOK = True Then
        Unload Me
    End If
    
    Exit Sub
  
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans = True Then
        cnRweb.RollbackTrans
    End If
    
    bAllOK = False
    LogError lErr, sErr, Me.Name & ".btnClose_Click"
    Resume exit_sub
    
End Sub


Private Sub btnDelete_Click()
Dim sKey As String

    On Error Resume Next
    sKey = DataGrid.Columns(0).value
    If IsEmpty(sKey) Then Exit Sub
    If IsNull(sKey) Then Exit Sub
    If Trim$(sKey) = "" Then Exit Sub
    
    On Error GoTo err_handler
    
    If MsgBox("Delete Current Record?", vbQuestion + vbYesNo, "Confirm Delete") = vbYes Then
        DataGrid.Delete
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    Resume exit_sub
End Sub


Private Sub cmdGetLogo_Click(index As Integer)
Dim sFileName As String

    On Error Resume Next
    dlgOpen.Filter = "All Picture Files|*.bmp;*.dib;*.gif;*.jpg;*.wmf;*emf;*.ico;*.cur" _
        & "|Bitmaps (*.bmp;*.dib)|*.bmp;*.dib|GIF Images (*.gif)|*.gif|JPEG Images (.jpg)|*.jpg" _
        & "|Metafiles (*.wmf;*emf)|*.wmf;*.emf|Icons (*.ico;*.cur)|*.ico;*.cur" _
        & "|All files (*.*)|*.*"
    dlgOpen.FilterIndex = 1
    
    On Error GoTo err_handler
    dlgOpen.ShowOpen
    
    sFileName = dlgOpen.FileName
    
    If index = 1 Then       'Logo1
        txtFields(0).Text = sFileName
        
        picLogo1.Picture = LoadPicture(sFileName)
        rsLogo!LogoWidth = (picLogo1.ScaleWidth / Screen.TwipsPerPixelX)
        rsLogo!LogoHeight = (picLogo1.ScaleHeight / Screen.TwipsPerPixelY)
        FileToBlob sFileName, rsLogo!logoObject, BLOCK_SIZE
        
        'txtFields(12).Text = picLogo1.ScaleWidth / Screen.TwipsPerPixelX
        'txtFields(13).Text = picLogo1.ScaleHeight / Screen.TwipsPerPixelY
        
        Call DrawLogo(1)
        'Hide Draw Logo Footer
        'Call DrawLogo(2)
        'Hide Draw Logo Footer
    End If
    
    rsLogo.Update
    mbDataChanged = True

exit_sub:
    Exit Sub
    
err_handler:
    If Err.Number <> 32755 Then
        LogError Err.Number, Err.Description, Me.Name & ".cmdGetLogo_Click"
    End If
    Resume exit_sub
End Sub


Public Function InitForm() As Boolean
Dim sSql As String
Dim bAllOK As Boolean
Dim sLogoFile As String
Dim objColumn As TrueDBGrid80.Column

    On Error GoTo err_handler
    
    With DataGridHdr
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
    
        'Report Name
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = False:
            .Caption = "Report Name"
            .Alignment = dbgCenter
        End With
        
        'Report Header
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = False:
            .Caption = "Report Header Logo"
            .Alignment = dbgCenter
        End With
        
        'Page Header
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = False
            .Caption = "Page Header Logo"
            .Alignment = dbgCenter
        End With
    End With
    
    With DataGrid
        
        Do While .Columns.Count > 0
            .Columns.Remove 0
        Loop
        
        'ReportNameID
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "ReportNameID"
        End With

        'ReportName
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Locked = True
            .Caption = "Report Name"
            .DataWidth = 100
            .FetchStyle = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleColumn
        End With

        'ReportButton
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = False '.Visible
            .Caption = "..."
            .Alignment = dbgCenter
            .ButtonAlways = True
            .ButtonText = TrueDBGrid80.FetchCellStyleConstants.dbgFetchCellStyleColumn
        End With

        'LogoID
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = False: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "LogoID"
        End With
        
        'LogoObject1Top
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Top"
            .EditMask = "#####"
        End With

        'LogoObject1Left
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Left"
            .EditMask = "#####"
        End With
        
        'LogoObject1_X_Aspect_Ratio
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Aspect Ratio X"
            .EditMask = "###"
        End With
        
        'LogoObject1_Y_Aspect_Ratio
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Aspect Ratio Y"
            .EditMask = "###"
        End With
        
        'LogoObject1Top
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Top"
            .EditMask = "#####"
        End With

        'LogoObject1Left
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Left"
            .EditMask = "#####"
        End With
        
        'LogoObject1_X_Aspect_Ratio
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Aspect Ratio X"
            .EditMask = "###"
        End With
        
        'LogoObject1_Y_Aspect_Ratio
        Set objColumn = .Columns.Add(.Columns.Count)
        With objColumn
            .Visible = True: .Locked = Not .Visible: .AllowSizing = .Visible
            .Caption = "Aspect Ratio Y"
            .EditMask = "###"
        End With
        
    End With
    
    
    mbAddNewFlag = True
    
    sSql = "SELECT LogoID,Logotype,LogoPath,LogoObjectComments,LogoObject,LogoWidth,LogoHeight " _
        & " FROM Logos "
    Set rsLogo = New Recordset
    rsLogo.CursorLocation = adUseServer
   RWEB_Open
    rsLogo.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsLogo.Properties("Update Criteria") = adCriteriaKey
    If Not (rsLogo.ActiveConnection Is Nothing) Then
        Set rsLogo.ActiveConnection = Nothing
    End If
  
    If rsLogo.State = adStateOpen Then
        If rsLogo.EOF = False Then
            mbAddNewFlag = False
            
            sCurLogoID = rsLogo!LogoID
            
            If IsNull(rsLogo!LogoPath) Then
                txtFields(0).Text = ""
            Else
                txtFields(0).Text = rsLogo!LogoPath
            End If
            
            If IsNull(rsLogo!LogoObjectComments) Then
                txtFields(14).Text = ""
            Else
                txtFields(14).Text = rsLogo!LogoObjectComments
            End If
            
            Call BlobToFile(rsLogo!logoObject, sLogoFile)
            
            On Error Resume Next
            Set picLogo1.Picture = LoadPicture(sLogoFile)
            On Error GoTo err_handler
            
            
            'picLogo1.DataField = Empty
            'Set picLogo1.DataSource = rsLogo '.DataSource
            'picLogo1.DataField = "LogoObject"
            'DoEvents
            ''picLogo1.Refresh
            'picLogo1.DataField = Empty
            '
            'If Not (picLogo1.DataSource Is Nothing) Then
            '    Set picLogo1.DataSource = Nothing
            'End If
            
        End If
    End If
    
    If mbAddNewFlag = True Then
        sCurLogoID = CreateGUID
        rsLogo.AddNew
        
        rsLogo!LogoID = sCurLogoID
        rsLogo!LogoType = "LOGO"
        rsLogo.Update
    End If
    
    
    sSql = "SELECT ReportNameID,ReportName,LogoID," _
        & "   LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio,LogoObject1_Y_Aspect_Ratio, " _
        & "   LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio,LogoObject2_Y_Aspect_Ratio " _
        & " FROM LU_Reports " _
        & " WHERE LogoID = " & SqlChar(sCurLogoID) _
        & " ORDER BY ReportName "
    Set rsData = New Recordset
    rsData.CursorLocation = adUseServer
    RWEB_Open
    rsData.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rsData.Properties("Update Criteria") = adCriteriaKey
    If Not (rsData.ActiveConnection Is Nothing) Then
        Set rsData.ActiveConnection = Nothing
    End If
    
    MaxCol = DataGrid.Columns.Count
    MaxRow = rsData.RecordCount
    DataGrid.ReBind
    DataGrid.ApproxCount = MaxRow
    
    If MaxRow > 0 Then
        rsData.MoveFirst
        DataGrid.Bookmark = MakeBookmark(rsData.AbsolutePosition)
    End If
    
    mbDataChanged = False
    
    bAllOK = True
    
exit_function:
    InitForm = bAllOK
        
    If Not (rsData Is Nothing) Then
        If Not (rsData.ActiveConnection Is Nothing) Then
            Set rsData.ActiveConnection = Nothing
        End If
    End If
    If Not (rsLogo Is Nothing) Then
        If Not (rsLogo.ActiveConnection Is Nothing) Then
            Set rsLogo.ActiveConnection = Nothing
        End If
    End If
   RWEB_Close
    
    If Not (objColumn Is Nothing) Then
        Set objColumn = Nothing
    End If
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitForm"
    bAllOK = False
    Resume exit_function

End Function


Private Sub DrawLogo(ByVal nLogo As Integer)
Dim lVar As Long

    Select Case nLogo
        Case 1
            imgLogo1.Picture = picLogo1.Picture
            
            lVar = 0
            On Error Resume Next
            lVar = DataGrid.Columns(colLogo1AspectX).value
            If lVar < 1 Or lVar > 100 Then lVar = 100
            imgLogo1.Width = picLogo1.ScaleWidth * (lVar / 100)
            
            lVar = 0
            On Error Resume Next
            lVar = DataGrid.Columns(colLogo1AspectY).value
            If lVar < 1 Or lVar > 100 Then lVar = 100
            imgLogo1.Height = picLogo1.ScaleHeight * (lVar / 100)
        
        ''Hide Draw Logo Footer
'        Case 2
'            imgLogo2.Picture = picLogo1.Picture
'
'            lVar = 0
'            On Error Resume Next
'            lVar = DataGrid.Columns(colLogo2AspectX).value
'            If lVar < 1 Or lVar > 100 Then lVar = 100
'            imgLogo2.Width = picLogo1.ScaleWidth * (lVar / 100)
'
'            lVar = 0
'            On Error Resume Next
'            lVar = DataGrid.Columns(colLogo2AspectY).value
'            If lVar < 1 Or lVar > 100 Then lVar = 100
'            imgLogo2.Height = picLogo1.ScaleHeight * (lVar / 100)
      'Hide Draw Logo Footer
    End Select
End Sub


Private Sub DataGrid_AfterColUpdate(ByVal ColIndex As Integer)
    
    Select Case ColIndex
        Case colLogo1AspectX, colLogo1AspectY
            Call DrawLogo(1)
            
         'Hide Draw Logo Footer
'        Case colLogo2AspectX, colLogo2AspectY
'            Call DrawLogo(2)
         'Hide Draw Logo Footer
    End Select
    
End Sub


Private Sub DataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
Dim sField As String
Dim lVar As Long
Dim bDrawLogo1 As Boolean
'Dim bDrawLogo2 As Boolean 'Hide Draw Logo Footer

    bDrawLogo1 = False
    'bDrawLogo2 = False 'Hide Draw Logo Footer

    If IsEmpty(OldValue) Then
        sField = DataGrid.Columns(colReportButton).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colReportButton).value = "..."
        End If
        
        sField = DataGrid.Columns(colLogo1Top).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1Top).value = 0
        End If
        sField = DataGrid.Columns(colLogo1Left).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1Left).value = 0
        End If
        sField = DataGrid.Columns(colLogo1AspectX).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1AspectX).value = 100
            bDrawLogo1 = True
        End If
        sField = DataGrid.Columns(colLogo1AspectY).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1AspectY).value = 100
            bDrawLogo1 = True
        End If
    
    'Hide Draw Logo Footer
'        sField = DataGrid.Columns(colLogo2Top).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2Top).value = 0
'        End If
'        sField = DataGrid.Columns(colLogo2Left).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2Left).value = 0
'        End If
'        sField = DataGrid.Columns(colLogo2AspectX).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2AspectX).value = 100
'            bDrawLogo2 = True
'        End If
'        sField = DataGrid.Columns(colLogo2AspectY).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2AspectY).value = 100
'            bDrawLogo2 = True
'        End If
      'Hide Draw Logo Footer
    
        If bDrawLogo1 = True Then
            Call DrawLogo(1)
        End If
        
        'Hide Draw Logo Footer
'        If bDrawLogo2 = True Then
'            Call DrawLogo(2)
'        End If
         'Hide Draw Logo Footer
    
    End If
    
    Select Case ColIndex
        Case colLogo1AspectX, colLogo1AspectY, colLogo2AspectX, colLogo2AspectY
            sField = DataGrid.Columns(ColIndex).value
            lVar = val(sField)
            If lVar < 1 Or lVar > 100 Then
                Cancel = True
            End If
         'Hide Draw Logo Footer
'        Case colLogo1Top, colLogo1Left, colLogo2Top, colLogo2Left
'            sField = DataGrid.Columns(ColIndex).value
'            lVar = val(Trim$(sField))
'            If Format(lVar) <> Trim$(sField) Then
'                Cancel = True
'            End If
         'Hide Draw Logo Footer
   
    End Select
    
End Sub


Private Sub DataGrid_ButtonClick(ByVal ColIndex As Integer)
Dim sFileName As String

    If ColIndex <> colReportButton Then
        Exit Sub
    End If
    
    On Error Resume Next
    dlgOpen.Filter = "Report Files (*.rpt)|*.rpt|All files (*.*)|*.*"
    dlgOpen.FilterIndex = 1
    dlgOpen.InitDir = sDBPath
    On Error GoTo err_handler
    dlgOpen.ShowOpen
    
    sFileName = dlgOpen.FileTitle
    DataGrid.Columns(colReportName).value = sFileName
        
Dim sField As String
Dim lVar As Long
Dim bDrawLogo1 As Boolean
'Dim bDrawLogo2 As Boolean 'Hide Draw Logo Footer

    bDrawLogo1 = False
    'bDrawLogo2 = False 'Hide Draw Logo Footer

    'If IsEmpty(OldValue) Then
        sField = DataGrid.Columns(colReportButton).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colReportButton).value = "..."
        End If
        
        sField = DataGrid.Columns(colLogo1Top).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1Top).value = 0
        End If
        sField = DataGrid.Columns(colLogo1Left).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1Left).value = 0
        End If
        sField = DataGrid.Columns(colLogo1AspectX).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1AspectX).value = 100
            bDrawLogo1 = True
        End If
        sField = DataGrid.Columns(colLogo1AspectY).value
        If IsEmpty(sField) Or Len(sField) = 0 Then
            DataGrid.Columns(colLogo1AspectY).value = 100
            bDrawLogo1 = True
        End If
    
    'Hide Draw Logo Footer
'        sField = DataGrid.Columns(colLogo2Top).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2Top).value = 0
'        End If
'        sField = DataGrid.Columns(colLogo2Left).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2Left).value = 0
'        End If
'        sField = DataGrid.Columns(colLogo2AspectX).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2AspectX).value = 100
'            bDrawLogo2 = True
'        End If
'        sField = DataGrid.Columns(colLogo2AspectY).value
'        If IsEmpty(sField) Or Len(sField) = 0 Then
'            DataGrid.Columns(colLogo2AspectY).value = 100
'            bDrawLogo2 = True
'        End If
    'Hide Draw Logo Footer
    
        If bDrawLogo1 = True Then
            Call DrawLogo(1)
        End If
        
        'Hide Draw Logo Footer
'        If bDrawLogo2 = True Then
'            Call DrawLogo(2)
'        End If
         'Hide Draw Logo Footer
    
    'End If
        
    mbDataChanged = True

exit_sub:
    Exit Sub
    
err_handler:
    If Err.Number <> 32755 Then
        LogError Err.Number, Err.Description, Me.Name & ".DataGrid_ButtonClick"
    End If
    Resume exit_sub
End Sub


Private Sub DataGrid_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Call RedrawHeader
End Sub


Private Sub RedrawHeader()
Dim snWidth As Single
Dim iLeftCol As Long
Dim icol As Long

    'On Error Resume Next
    
    With DataGrid
        iLeftCol = .LeftCol
        
        If iLeftCol <= colReportButton Then
            snWidth = 0
            For icol = colReportName To colReportButton
                If iLeftCol <= icol And (.Splits(.Split).Columns(icol).Visible = True) Then
                    snWidth = snWidth + .Splits(.Split).Columns(icol).Width
                End If
            Next
            DataGridHdr.Splits(0).Columns(0).Width = snWidth
        End If
    
        If iLeftCol <= colLogo1AspectY Then
            snWidth = 0
            For icol = colLogo1Top To colLogo1AspectY
                If iLeftCol <= icol And (.Splits(.Split).Columns(icol).Visible = True) Then
                    snWidth = snWidth + .Splits(.Split).Columns(icol).Width
                End If
            Next
            DataGridHdr.Splits(0).Columns(1).Width = snWidth
        End If
    
        If iLeftCol <= colLogo2AspectY Then
            snWidth = 0
            For icol = colLogo2Top To colLogo2AspectY
                If iLeftCol <= icol And (.Splits(.Split).Columns(icol).Visible = True) Then
                    snWidth = snWidth + .Splits(.Split).Columns(icol).Width
                End If
            Next
            DataGridHdr.Splits(0).Columns(2).Width = snWidth
        End If
    
            
        Select Case iLeftCol
            Case colReportName, colReportButton
                DataGridHdr.LeftCol = 0
            Case colLogo1Top To colLogo1AspectY
                DataGridHdr.LeftCol = 1
            Case colLogo2Top To colLogo2AspectY
                DataGridHdr.LeftCol = 2
        End Select
        
    End With
End Sub


Private Sub DataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    If Col = colReportName Then
        CellStyle.BackColor = NOEDIT_BACKCOLOUR
    End If
End Sub

Private Sub DataGrid_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyControl Then
        DataGrid.EditActive = True
    End If

End Sub


Private Sub DataGrid_LeftColChange(ByVal SplitIndex As Integer)

    Call RedrawHeader

End Sub


Private Sub DataGrid_LostFocus()
    If DataGrid.DataChanged Then DataGrid.Update
End Sub


Private Sub DataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Call DrawLogo(1)
    Call DrawLogo(2)
End Sub


Private Sub DataGrid_SelChange(Cancel As Integer)
    DataGrid.SetFocus
End Sub


Private Sub DataGrid_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
Dim i As Integer, non_null As Integer, icount As Integer
Dim NewVal As Variant
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

'x    NewSideTrackParentID = HoleId

    'Loop over all the columns of the row, storing non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        'Note that since only one row of data may be
        'added at a time, the first index of the row
        'buffer Value array is always 0.
        NewVal = RowBuf.value(0, i)
        If IsNull(NewVal) Then
            'The row buffer does not contain a value for
            'this column.  A default value should be set.
            'A convenient value is the default value for
            'the column.
            NewVal = DataGrid.Columns(i).defaultValue
        Else
            'Now store the new values.
            If Not StoreUserData(NewRowBookmark, i, NewVal) Then
                'Storage of the data has failed.  Delete the
                'added row using a function, DeleteRow, which
                'takes a bookmark as an argument.  Also,
                'indicate that the update has failed by setting
                'RowCount to 0.
                DeleteRow NewRowBookmark
                RowBuf.RowCount = 0
                Exit Sub          ' It failed, so exit the event.
            Else
'x                If i = 1 Then
'x                    NewSideTrackParentID = NewVal
'x                End If
                icount = icount + 1  'count successful column changes
            End If
        End If
    Next i
  
    If icount > 0 Then
        rsData.Update
        mbDataChanged = True
    End If
   
       
    'DataGrid.Enabled = False
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundAddData"
    Resume exit_sub

End Sub


Private Sub DataGrid_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null

End Sub


Private Sub DataGrid_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
  
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    
    RowsFetched = 0
      
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, ColIndex)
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
    DataGrid.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundReadDataEx"
    Resume exit_sub
  
End Sub


Private Sub DataGrid_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
Dim i As Integer, icount As Integer
  
    On Error GoTo err_handler
    
    'Loop over all the columns of the row, storing
    'all values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, RowBuf.value(0, i)) Then
                RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i
    
    If icount > 0 Then
        rsData.Update
        mbDataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DataGrid_UnboundWriteData"
    Resume exit_sub
    
End Sub



Private Sub Form_Load()
    
   FontFormControls Me
   
   'picGrid.Visible = False
   DataGrid.Visible = True
   
   
   DataGridHdr.Visible = False
   picGrid.BorderStyle = 0
   picLogo2Container.Visible = False
   lblLabels(3).Visible = False
   btnDelete.Visible = False
    
    picLogo1.AutoSize = True
    picLogo1.BorderStyle = 0
    picLogo1.Visible = False

    imgLogo1.Move 0, 0
    imgLogo1.ZOrder
    imgLogo1.Stretch = True
    
'    imgLogo2.Move 0, 0
'    imgLogo1.ZOrder
'    imgLogo2.Stretch = True
    
    
    txtFields(0).Locked = True: txtFields(0).BackColor = NOEDIT_BACKCOLOUR
    
    'Hide untuk Grid dan Image Footer
'    With DataGrid
'        .HeadLines = 2
'        .BorderStyle = dbgNoBorder
'
'        .HeadingStyle.BackColor = vb3DFace
'        .HeadingStyle.Font.Bold = False
'        '.HeadingStyle.Alignment = dbgCenter
'
'        .AllowColMove = False
'        .AllowColSelect = False
'
'        'Setup read-write security
'        .AllowAddNew = bWriteOK
'        .AllowDelete = False
'        btnDelete.Enabled = bWriteOK
'        .AllowUpdate = bWriteOK
'    End With
'
'    With DataGridHdr
'        .BorderStyle = dbgNoBorder
'        .ScrollBars = dbgNone
'        .AllowAddNew = False
'        .AllowDelete = False
'        .AllowUpdate = False
'        .RecordSelectors = True 'False
'        .HeadLines = 1
'        .HeadingStyle.BackColor = vb3DFace
'        .HeadingStyle.Font.Bold = False
'    End With
    'Hide untuk Grid dan Image Footer
    
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mbDataChanged = True Then
        If MsgBox("Changes have been made. Do you want to lose the changes?", vbQuestion + vbYesNo, "Lose Changes") = vbNo Then
            Cancel = True
            Exit Sub
        End If
    End If
End Sub


Private Sub Form_Resize()

Dim sWidth As Single
Dim lVar As Long
Dim sFirstColLeft As Single
    
    'If Me.Height < 6000 Then Me.Height = 6000
    'If Me.Width < 7500 Then Me.Width = 7500
    
    btnClose.Left = Me.ScaleWidth - btnClose.Width - (Screen.TwipsPerPixelX * 4)
    btnClose.Top = Me.ScaleHeight - btnClose.Height - (Screen.TwipsPerPixelY * 4)
    
    btnDelete.Move (Screen.TwipsPerPixelX * 4), btnClose.Top, btnClose.Width, btnClose.Height
    
    'Hide Draw Logo Footer
    picGrid.Left = (Screen.TwipsPerPixelX * 4)
    picGrid.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 8)
    picGrid.Top = picLogo1Container.Top + picLogo1Container.Height + (Screen.TwipsPerPixelY * 6)
    picGrid.Height = btnClose.Top - picGrid.Top - (Screen.TwipsPerPixelY * 6)
'
'    DataGridHdr.Left = 0
'    DataGridHdr.Width = picGrid.ScaleWidth
'    DataGridHdr.Top = 0
'    DataGridHdr.Height = DataGridHdr.RowHeight + (Screen.TwipsPerPixelY * 2)
'
'    DataGrid.Left = 0
'    DataGrid.Width = picGrid.ScaleWidth
'    DataGrid.Top = DataGridHdr.Top + DataGridHdr.Height
'    DataGrid.Height = picGrid.ScaleHeight - DataGrid.Top
'
'
'    For lVar = 0 To DataGrid.Columns.Count - 1
'        If DataGrid.Columns(lVar).Visible = True Then
'            sFirstColLeft = DataGrid.Columns(lVar).Left
'            Exit For
'        End If
'    Next lVar
'
'    sWidth = (DataGrid.Width - sFirstColLeft - (DataGrid.VScrollWidth * 2.5) - (Screen.TwipsPerPixelX * 2)) / 100
   'Hide Draw Logo Footer
   
On Error Resume Next
'Hide Draw Logo Footer
'    With DataGrid
'        .Columns(colReportName).Width = sWidth * 40     'Report Name
'        .Columns(colReportButton).Width = (.VScrollWidth * 1.5)  'Report Name Button
'        .Columns(colLogo1Top).Width = sWidth * 7        'Top
'        .Columns(colLogo1Left).Width = sWidth * 7       'Left
'        .Columns(colLogo1AspectX).Width = sWidth * 8    'Aspect Ratio X
'        .Columns(colLogo1AspectY).Width = sWidth * 8    'Aspect Ratio Y
'        .Columns(colLogo2Top).Width = sWidth * 7        'Top
'        .Columns(colLogo2Left).Width = sWidth * 7       'Left
'        .Columns(colLogo2AspectX).Width = sWidth * 8    'Aspect Ratio X
'        .Columns(colLogo2AspectY).Width = sWidth * 8    'Aspect Ratio Y
'
'    End With
'Hide Draw Logo Footer

    Call RedrawHeader
    
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
    
    If Not (rsData Is Nothing) Then
        If rsData.State <> adStateClosed Then
            rsData.Close
        End If
        Set rsData = Nothing
    End If
    If Not (rsLogo Is Nothing) Then
        If rsLogo.State <> adStateClosed Then
            rsLogo.Close
        End If
        Set rsLogo = Nothing
    End If
    
    RWEB_Close
    
    Screen.MousePointer = vbDefault
    
End Sub


      

Private Sub txtFields_Change(index As Integer)
    mbDataChanged = True
End Sub


Private Function GetNewBookmark() As Variant
Dim NewLookupID As String
'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

    Err.Clear
    
    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_Start)
    
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rsData.AddNew
 
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    On Error Resume Next
    
    NewLookupID = CreateGUID
    rsData![ReportNameID] = NewLookupID
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    On Error GoTo err_handler
    rsData.fields("LogoID") = sCurLogoID
    
    If IsNull(DataGrid.Columns(colReportName).value) Or IsEmpty(DataGrid.Columns(colReportName).value) Then
        rsData![ReportName] = ""
    Else
        rsData![ReportName] = DataGrid.Columns(colReportName).value
    End If
    
    If IsNull(DataGrid.Columns(colLogo1Top).value) Or IsEmpty(DataGrid.Columns(colLogo1Top).value) Then
        rsData![LogoObject1Top] = 0
    Else
        rsData![LogoObject1Top] = DataGrid.Columns(colLogo1Top).value
    End If
    If IsNull(DataGrid.Columns(colLogo1Left).value) Or IsEmpty(DataGrid.Columns(colLogo1Left).value) Then
        rsData![LogoObject1Left] = 0
    Else
        rsData![LogoObject1Left] = DataGrid.Columns(colLogo1Left).value
    End If
    If IsNull(DataGrid.Columns(colLogo1AspectX).value) Or IsEmpty(DataGrid.Columns(colLogo1AspectX).value) Then
        rsData![LogoObject1_X_Aspect_Ratio] = 100
    Else
        rsData![LogoObject1_X_Aspect_Ratio] = DataGrid.Columns(colLogo1AspectX).value
    End If
    If IsNull(DataGrid.Columns(colLogo1AspectY).value) Or IsEmpty(DataGrid.Columns(colLogo1AspectY).value) Then
        rsData![LogoObject1_Y_Aspect_Ratio] = 100
    Else
        rsData![LogoObject1_Y_Aspect_Ratio] = DataGrid.Columns(colLogo1AspectY).value
    End If
    
    If IsNull(DataGrid.Columns(colLogo2Top).value) Or IsEmpty(DataGrid.Columns(colLogo2Top).value) Then
        rsData![LogoObject2Top] = 0
    Else
        rsData![LogoObject2Top] = DataGrid.Columns(colLogo2Top).value
    End If
    If IsNull(DataGrid.Columns(colLogo2Left).value) Or IsEmpty(DataGrid.Columns(colLogo2Left).value) Then
        rsData![LogoObject2Left] = 0
    Else
        rsData![LogoObject2Left] = DataGrid.Columns(colLogo2Left).value
    End If
    If IsNull(DataGrid.Columns(colLogo2AspectX).value) Or IsEmpty(DataGrid.Columns(colLogo2AspectX).value) Then
        rsData![LogoObject2_X_Aspect_Ratio] = 100
    Else
        rsData![LogoObject2_X_Aspect_Ratio] = DataGrid.Columns(colLogo2AspectX).value
    End If
    If IsNull(DataGrid.Columns(colLogo2AspectY).value) Or IsEmpty(DataGrid.Columns(colLogo2AspectY).value) Then
        rsData![LogoObject2_Y_Aspect_Ratio] = 100
    Else
        rsData![LogoObject2_Y_Aspect_Ratio] = DataGrid.Columns(colLogo2AspectY).value
    End If
    
    Call DrawLogo(1)
    Call DrawLogo(2)
    
    rsData.Update
    
    'Calibrate the scroll bars based on the new dataset size.
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"
    Resume exit_function

End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
Dim bm As Variant
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rsData.Bookmark
        On Error GoTo err_handler
        
        rsData.AbsolutePosition = index
        
        Select Case Col
            Case colReportNameID: GetUserData = rsData![ReportNameID]
            Case colReportName: GetUserData = rsData![ReportName]
            Case colReportButton: GetUserData = "..."
            Case colLogoID: GetUserData = rsData![LogoID]
            Case colLogo1Top: GetUserData = rsData![LogoObject1Top]
            Case colLogo1Left: GetUserData = rsData![LogoObject1Left]
            Case colLogo1AspectX: GetUserData = rsData![LogoObject1_X_Aspect_Ratio]
            Case colLogo1AspectY: GetUserData = rsData![LogoObject1_Y_Aspect_Ratio]
            Case colLogo2Top: GetUserData = rsData![LogoObject2Top]
            Case colLogo2Left: GetUserData = rsData![LogoObject2Left]
            Case colLogo2AspectX: GetUserData = rsData![LogoObject2_X_Aspect_Ratio]
            Case colLogo2AspectY: GetUserData = rsData![LogoObject2_Y_Aspect_Ratio]
            Case Else
                'this should not have happened!
        End Select
        
        On Error Resume Next
        rsData.Bookmark = bm
        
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


Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim index As Long
Dim lVar As Long

    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
        rsData.AbsolutePosition = index
        mbDataChanged = True
       
        Select Case Col
            Case colReportNameID: rsData![ReportNameID] = IIf(Len(Userval) = 0, Null, Userval)
            Case colReportName: rsData![ReportName] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogoID: rsData![LogoID] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo1Top: rsData![LogoObject1Top] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo1Left: rsData![LogoObject1Left] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo1AspectX: rsData![LogoObject1_X_Aspect_Ratio] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo1AspectY: rsData![LogoObject1_Y_Aspect_Ratio] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo2Top: rsData![LogoObject2Top] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo2Left: rsData![LogoObject2Left] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo2AspectX: rsData![LogoObject2_X_Aspect_Ratio] = IIf(Len(Userval) = 0, Null, Userval)
            Case colLogo2AspectY: rsData![LogoObject2_Y_Aspect_Ratio] = IIf(Len(Userval) = 0, Null, Userval)
            
            Case Else
            ' this should not have happened!
        End Select
       
        StoreUserData = True
       
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume exit_function
    
End Function


Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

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
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rsData.AbsolutePosition = index
    
    rsData.Delete
    
    DeleteRow = True
    mbDataChanged = True
    
    'update parent hole combo
    'SetParentHoleCombo
  
    
    'Calibrate scroll bars based on new dataset size
    DataGrid.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
    Resume exit_function

End Function

