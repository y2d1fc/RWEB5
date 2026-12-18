VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLOpsAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Logging Operations"
   ClientHeight    =   5970
   ClientLeft      =   2640
   ClientTop       =   2385
   ClientWidth     =   5550
   HelpContextID   =   41
   Icon            =   "WLOPSAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5970
   ScaleWidth      =   5550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   5520
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   5520
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Operation Events"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin MSComCtl2.DTPicker dtpEventDateTimeFrom 
         Height          =   315
         Left            =   360
         TabIndex        =   11
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16252929
         CurrentDate     =   36711
      End
      Begin VB.TextBox txtElapsedTime 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   2130
         Locked          =   -1  'True
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox txtEventDescription 
         Height          =   2055
         Left            =   360
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   3000
         Width           =   4575
      End
      Begin MSComCtl2.DTPicker dtpEventDateTimeTo 
         Height          =   315
         Left            =   2880
         TabIndex        =   12
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16252929
         CurrentDate     =   36711
      End
      Begin TrueDBGrid80.TDBGrid dbLogCodes 
         Height          =   315
         Left            =   360
         TabIndex        =   13
         Top             =   2220
         Width           =   2055
         _ExtentX        =   3625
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
      Begin TrueDBGrid80.TDBGrid dbEventCodes 
         Height          =   315
         Left            =   2880
         TabIndex        =   14
         Top             =   2220
         Width           =   1935
         _ExtentX        =   3413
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
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=25,.parent=7,.locked=0"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=21,.alignment=3,.locked=0"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22,.alignment=3"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23,.alignment=3"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25,.locked=0"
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
      Begin VB.Label lblElapsedTime 
         Caption         =   "Elapsed Time (x)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   1410
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "TO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   8
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Logging Event Code"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   2880
         TabIndex        =   7
         Top             =   1920
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Logging Code"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   6
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "Event Description"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   5
         Top             =   2760
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "FROM"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   4
         Top             =   360
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmWLOpsAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rs_LogCodes As ADODB.Recordset
'Public rs_EventCodes As ADODB.Recordset
'Private db As DAO.Database
Dim isAdd As Boolean
Dim iActionx As Integer
' Return value = {OK,CANCEL}
Public Retval As Integer

Dim xLogCodes As XArrayDB
Dim xEventCodes As XArrayDB


Public Sub InitialiseAdd()
  
    On Error GoTo err_handler
  
    ' We're adding a new Ops Event
    Retval = ok
    isAdd = True
    btnOK.Caption = "Add"
    btnCancel.Visible = True
    frmWLOpsAE.Caption = "Wireline Ops - Add Event"
    
    ' Display the initial information on the form
    'dtpEventDateTimeTo.Value = Format(Now(), "dd-Mmm-yyyy HH:nn")
    'dtpEventDateTimeFrom.Value = Format(Now(), "dd-Mmm-yyyy HH:nn")
    txtElapsedTime = ""
    txtEventDescription.Text = ""
    'dbcLogCodes.Value = ""
    xLogCodes(0, 0) = ""
    dbLogCodes.ReBind

    xEventCodes(0, 0) = ""
    dbEventCodes.ReBind
    ControlsChanged Me, True
    

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseAdd"
    Resume exit_sub

End Sub


Public Sub InitialiseEdit()
    
   'Ensure we are accessing the Log_Codes Database
   'UpDateCodes
   'UpdateEvents
   ' We're editing an existing Ops event
   Retval = ok
   isAdd = False
   btnOK.Caption = "OK"
   'iActionx = cmdAdd.left
   btnCancel.Visible = True
   
   If bWriteOK Then
      frmWLOpsAE.Caption = "Edit Existing Event Record"
   Else
      frmWLOpsAE.Caption = "View Existing Event Record"
   End If
   
   ControlsChanged Me, False
   
   LockFormControls Me
   btnCancel.Enabled = True
    
   ' Display the initial information on the form
End Sub


Private Function ValidateOps()
    ' Ops Validation goes here
    ValidateOps = ""
    'Check Mandatory Fields
    'If Not (Len(mtxtEventDateFrom.Text) > 0) Then
    '    ValidateOps = "Event Date From" & VMANDATORY
    '    Call MoveToTextBox(mtxtEventDateFrom)
    'ElseIf Not (Len(mtxtEventTimeFrom.Text) > 0) Then
    '    ValidateOps = "Event_Time" & VMANDATORY
    '    Call MoveToTextBox(mtxtEventTimeFrom)
    'ElseIf Not (Len(mtxtEventDateTo.Text) > 0) Then
    '    ValidateOps = "Event_Date_To" & VMANDATORY
    '    Call MoveToTextBox(mtxtEventDateTo)
    'ElseIf Not (Len(mtxtEventTimeTo.Text) > 0) Then
    '    ValidateOps = "Event_Time To" & VMANDATORY
    '    Call MoveToTextBox(mtxtEventTimeTo)
    'End If
     
    ' Check if date is valid
    'If Not (IsValidDate(mtxtEventDateFrom.Text)) Then
    '    ValidateOps = "Event Date From" & VNOTDATE
    '    Call MoveToTextBox(mtxtEventDateFrom)
    'ElseIf Not (IsValidDate(mtxtEventDateTo.Text)) Then
    '    ValidateOps = "Event_Date_To" & VNOTDATE
    '    Call MoveToTextBox(mtxtEventDateTo)
    'End If
        
    ' Check if Time is valid
    'If Not (IsValidDate(mtxtEventTimeFrom.Text)) Then
    '    ValidateOps = "Event_Time From" & VNOTTIME
    '    Call MoveToTextBox(mtxtEventTimeFrom)
    'ElseIf Not (IsValidDate(mtxtEventTimeTo.Text)) Then
    '    ValidateOps = "Event_Time To" & VNOTTIME
    '    Call MoveToTextBox(mtxtEventTimeTo)
    'End If
    
    'Check that a valid Value is selected in the Log_Codes Combo Box.
    'If Len(dbcLogCodes.Text) = 0 Then
    If Len(dbLogCodes.Columns(0).value) = 0 Then
        ValidateOps = "Logging Code" & VMANDATORY
        dbLogCodes.SetFocus
    End If
    
   'Check that a valid Value is selected in the Event_Codes Combo Box.
    'If Len(dbcEventCodes.Text) = 0 Then
    If Len(dbEventCodes.Columns(0).value) = 0 Then
        ValidateOps = "Events Code" & VMANDATORY
        dbEventCodes.SetFocus
    End If
  
End Function
Private Sub btnCancel_Click()
On Error Resume Next
Retval = Cancel
Hide
End Sub
Private Sub btnOK_Click()
    On Error GoTo err_handler
    
    Dim sError As String
    
    ' Validate this information
    sError = ValidateOps()
    If Len(sError) = 0 Then
       ' Tell the calling function everything is hunky dory
        Retval = ok
        ' Hide the form
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
  Resume exit_sub


End Sub


Public Sub LoadEventCodes(ByVal ALogCode As String)
Dim cItem As TrueDBGrid80.ValueItem

    On Error GoTo err_handler
    
    frmWLOps.rs_WLEvents.Filter = "LCAuto = " & ALogCode
    dbEventCodes.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    Do While Not frmWLOps.rs_WLEvents.EOF
        'dbcEventCodes.Column() = frmWLOps.rs_WLEvents.GetRows
        cItem.value = frmWLOps.rs_WLEvents!WEAuto
        cItem.DisplayValue = frmWLOps.rs_WLEvents!Event_Description
        dbEventCodes.Columns(0).ValueItems.Add cItem
        frmWLOps.rs_WLEvents.MoveNext
    Loop
    
    xEventCodes(0, 0) = ""
    dbEventCodes.ReBind

exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbLogCodes_ComboSelect"
    Resume exit_sub
End Sub


Private Sub dbEventCodes_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
   If KeyAscii <> 0 Then
      Cancel = True
   End If
End Sub

Private Sub dbEventCodes_Click()
  If Me.Visible Then dbEventCodes.DataChanged = True
End Sub


Private Sub dbEventCodes_ComboSelect(ByVal ColIndex As Integer)
   dbEventCodes.EditActive = False
End Sub

Private Sub dbLogCodes_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
   If KeyAscii <> 0 Then
      Cancel = True
   End If
End Sub

Private Sub dbLogCodes_Change()
  dbLogCodes.DataChanged = True
End Sub

Private Sub dbLogCodes_ComboSelect(ByVal ColIndex As Integer)
    LoadEventCodes dbLogCodes.Columns(0).value
    dbLogCodes.EditActive = False
End Sub


Private Sub dtpEventDateTimeFrom_Change()
    dtpEventDateTimeFrom.DataChanged = True
    CalculateElapsedTime
End Sub

Private Sub dtpEventDateTimeFrom_Validate(Cancel As Boolean)
    CalculateElapsedTime
End Sub

Private Sub dtpEventDateTimeTo_Change()
   dtpEventDateTimeTo.DataChanged = True
   CalculateElapsedTime
End Sub

Private Sub dtpEventDateTimeTo_Validate(Cancel As Boolean)
   If dtpEventDateTimeFrom.DataChanged Then
      CalculateElapsedTime
   End If
End Sub

Private Sub Form_Activate()
    CalculateElapsedTime
End Sub


Private Sub Form_Load()

Dim sSql As String
Dim rs As ADODB.Recordset
Dim cItem As TrueDBGrid80.ValueItem

    On Error GoTo err_handler

   FontFormControls Me
   
    InitGridCombo dbLogCodes
    InitGridCombo dbEventCodes
  
   dbLogCodes.EditActive = False
   dbEventCodes.EditActive = False
   
    Set xLogCodes = New XArrayDB
    xLogCodes.ReDim 0, 0, 0, 0
    Set dbLogCodes.Array = xLogCodes
    dbLogCodes.ReBind
  
    Set xEventCodes = New XArrayDB
    xEventCodes.ReDim 0, 0, 0, 0
    Set dbEventCodes.Array = xEventCodes
    dbEventCodes.ReBind
  
    dtpEventDateTimeFrom.CustomFormat = "dd-MMM-yyyy HH:mm"
    dtpEventDateTimeFrom.Format = dtpCustom
    dtpEventDateTimeTo.CustomFormat = "dd-MMM-yyyy HH:mm"
    dtpEventDateTimeTo.Format = dtpCustom
 
  
' Set db = OpenDatabase(sdbpathname)      'Ensure we are accessing the Log_Codes Database
' sSQL1 = "Select * FROM Wireline_Log_Codes ORDER BY Log_Description ASC"
' Set rs_LogCodes = db.OpenRecordset(sSQL1, dbOpenDynaset)
'
' sSQL = "SELECT Wireline_Log_Codes.Log_Code, " _
'   & "Wireline_Log_Codes.Log_Description " _
'   & "FROM Wireline_Log_Codes " _
'   & "ORDER BY Wireline_Log_Codes.Seq "
'
' Set rs_LogCodes = New ADODB.Recordset
' rs_LogCodes.CursorLocation = adUseClient
' Rweb_Open
' rs_LogCodes.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
' Set rs_LogCodes.ActiveConnection = Nothing
'
' Set rs_EventCodes = New ADODB.Recordset
' rs_EventCodes.CursorLocation = adUseClient
' sSQL = "SELECT Wireline_Log_Codes.Log_Code, " _
'  & "Wireline_Event_Codes.WEAuto, Wireline_Event_Codes.Event_Description " _
'  & "FROM Wireline_Log_Codes INNER JOIN Wireline_Event_Codes ON " _
'  & "Wireline_Log_Codes.Log_Code = Wireline_Event_Codes.Log_Code " _
'  & "ORDER BY Wireline_Log_Codes.Seq, Wireline_Event_Codes.Seq"
'
' rs_EventCodes.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
' Set rs_EventCodes.ActiveConnection = Nothing
' Rweb_Close
    
    'Populate the logging code Combo
    sSql = "SELECT LCAuto, Log_Description " _
      & "FROM Wireline_Log_Codes"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    dbLogCodes.Columns(0).ValueItems.Clear
    
    If rs.RecordCount = 0 Then
        dbLogCodes.Enabled = False
    Else
        dbLogCodes.Enabled = True
        'dbcLogCodes.Clear
        'dbcLogCodes.Column() = rs.GetRows
    
        Set cItem = New TrueDBGrid80.ValueItem
        Do While Not rs.EOF
            'dbcEventCodes.Column() = frmWLOps.rs_WLEvents.GetRows
            cItem.value = rs!LCAuto
            cItem.DisplayValue = rs!Log_Description
            dbLogCodes.Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
    
    End If
    
    rs.Close
    Set rs = Nothing
    
exit_sub:
   Retval = Cancel
   RWEB_Close
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume exit_sub

End Sub


Private Sub CalculateElapsedTime()
Dim i As Integer
Dim sAnswer As String
Dim dDate1 As Date
Dim dDate2 As Date

   dDate1 = dtpEventDateTimeFrom.value
   dDate2 = dtpEventDateTimeTo.value

   dDate1 = Format(dDate1, "dd/mmm/yyyy hh:nn"): dDate2 = Format(dDate2, "dd/mmm/yyyy hh:nn")
   'dtpEventDateTimeFrom.Value = dDate1
   'dtpEventDateTimeTo.Value = dDate2
     
   sAnswer = CStr(Format(DateDiff("s", dDate1, dDate2) / 3600, "##0.000")) '"##0.000"
   txtElapsedTime.Text = sAnswer
   If val(sAnswer) < 0 Then
      txtElapsedTime.BackColor = &HFF&
   Else
      txtElapsedTime.BackColor = &HC0FFC0
   End If
 
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
   If UnloadMode <> vbFormCode Then
      Retval = -1
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
 ' On Error Resume Next
 ' If Not rs_EventCodes Is Nothing Then
 '   rs_EventCodes.Close
 '   Set rs_EventCodes = Nothing
 ' End If
End Sub
