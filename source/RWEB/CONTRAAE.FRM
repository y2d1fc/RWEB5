VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmContractorsAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contractor's - Add / Edit"
   ClientHeight    =   3960
   ClientLeft      =   405
   ClientTop       =   1305
   ClientWidth     =   8760
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   48
   Icon            =   "CONTRAAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3960
   ScaleWidth      =   8760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnOK 
      Caption         =   "&Add"
      Height          =   375
      Left            =   3120
      TabIndex        =   13
      Top             =   3450
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4440
      TabIndex        =   14
      Top             =   3450
      Width           =   1095
   End
   Begin VB.Frame frameContractorDetails 
      Caption         =   "Contractor Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3165
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   8535
      Begin VB.TextBox txtServiceType 
         Height          =   315
         Left            =   4860
         Locked          =   -1  'True
         TabIndex        =   6
         Text            =   "Text2"
         Top             =   720
         Visible         =   0   'False
         Width           =   2385
      End
      Begin VB.TextBox txtContractorName 
         Height          =   315
         Left            =   4830
         Locked          =   -1  'True
         TabIndex        =   3
         Text            =   "Text1"
         Top             =   300
         Visible         =   0   'False
         Width           =   2355
      End
      Begin VB.TextBox txtAddressDetails 
         BackColor       =   &H8000000F&
         Height          =   1305
         Left            =   1680
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         Top             =   1740
         Width           =   6615
      End
      Begin VB.TextBox txtUnitNumber 
         Height          =   315
         Left            =   1680
         MaxLength       =   25
         TabIndex        =   10
         Top             =   1380
         Width           =   6615
      End
      Begin VB.TextBox txtUnitName 
         Height          =   315
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1020
         Width           =   6615
      End
      Begin TrueDBGrid80.TDBGrid dbContractorName 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   270
         Width           =   2985
         _ExtentX        =   5265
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
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(8)   =   ":id=4,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(9)   =   ":id=4,.fontname=Tahoma"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
         _StyleDefs(21)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0,.bold=0,.fontsize=825,.italic=0,.underline=0,.strikethrough=0"
         _StyleDefs(40)  =   ":id=29,.charset=0"
         _StyleDefs(41)  =   ":id=29,.fontname=Tahoma"
         _StyleDefs(42)  =   "Named:id=30:Heading"
         _StyleDefs(43)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(44)  =   ":id=30,.wraptext=-1"
         _StyleDefs(45)  =   "Named:id=31:Footing"
         _StyleDefs(46)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(47)  =   "Named:id=32:Selected"
         _StyleDefs(48)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(49)  =   "Named:id=33:Caption"
         _StyleDefs(50)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(51)  =   "Named:id=34:HighlightRow"
         _StyleDefs(52)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(53)  =   "Named:id=35:EvenRow"
         _StyleDefs(54)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(55)  =   "Named:id=36:OddRow"
         _StyleDefs(56)  =   ":id=36,.parent=29"
         _StyleDefs(57)  =   "Named:id=309:RecordSelector"
         _StyleDefs(58)  =   ":id=309,.parent=30"
         _StyleDefs(59)  =   "Named:id=316:FilterBar"
         _StyleDefs(60)  =   ":id=316,.parent=29"
      End
      Begin TrueDBGrid80.TDBGrid dbServiceType 
         Height          =   315
         Left            =   1680
         TabIndex        =   5
         Top             =   660
         Width           =   2985
         _ExtentX        =   5265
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
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(8)   =   ":id=4,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(9)   =   ":id=4,.fontname=Tahoma"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
         _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=307,.parent=2,.namedParent=309"
         _StyleDefs(21)  =   "FilterBarStyle:id=310,.parent=1,.namedParent=316"
         _StyleDefs(22)  =   "Splits(0).Style:id=21,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=38,.parent=4,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(24)  =   ":id=38,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(25)  =   ":id=38,.fontname=Tahoma"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=22,.parent=2,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(27)  =   ":id=22,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(28)  =   ":id=22,.fontname=Tahoma"
         _StyleDefs(29)  =   "Splits(0).FooterStyle:id=23,.parent=3"
         _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=24,.parent=5,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(31)  =   ":id=24,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(32)  =   ":id=24,.fontname=Tahoma"
         _StyleDefs(33)  =   "Splits(0).SelectedStyle:id=26,.parent=6"
         _StyleDefs(34)  =   "Splits(0).EditorStyle:id=25,.parent=7"
         _StyleDefs(35)  =   "Splits(0).HighlightRowStyle:id=27,.parent=8"
         _StyleDefs(36)  =   "Splits(0).EvenRowStyle:id=28,.parent=9"
         _StyleDefs(37)  =   "Splits(0).OddRowStyle:id=37,.parent=10"
         _StyleDefs(38)  =   "Splits(0).RecordSelectorStyle:id=308,.parent=307"
         _StyleDefs(39)  =   "Splits(0).FilterBarStyle:id=315,.parent=310"
         _StyleDefs(40)  =   "Splits(0).Columns(0).Style:id=54,.parent=21"
         _StyleDefs(41)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=22"
         _StyleDefs(42)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=23"
         _StyleDefs(43)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=25"
         _StyleDefs(44)  =   "Named:id=29:Normal"
         _StyleDefs(45)  =   ":id=29,.parent=0,.bold=0,.fontsize=825,.italic=0,.underline=0,.strikethrough=0"
         _StyleDefs(46)  =   ":id=29,.charset=0"
         _StyleDefs(47)  =   ":id=29,.fontname=Tahoma"
         _StyleDefs(48)  =   "Named:id=30:Heading"
         _StyleDefs(49)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(50)  =   ":id=30,.wraptext=-1"
         _StyleDefs(51)  =   "Named:id=31:Footing"
         _StyleDefs(52)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(53)  =   "Named:id=32:Selected"
         _StyleDefs(54)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(55)  =   "Named:id=33:Caption"
         _StyleDefs(56)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(57)  =   "Named:id=34:HighlightRow"
         _StyleDefs(58)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(59)  =   "Named:id=35:EvenRow"
         _StyleDefs(60)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(61)  =   "Named:id=36:OddRow"
         _StyleDefs(62)  =   ":id=36,.parent=29"
         _StyleDefs(63)  =   "Named:id=309:RecordSelector"
         _StyleDefs(64)  =   ":id=309,.parent=30"
         _StyleDefs(65)  =   "Named:id=316:FilterBar"
         _StyleDefs(66)  =   ":id=316,.parent=29"
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Address Details"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Unit Number"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Unit Name"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Service Type"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Contractor"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   330
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmContractorsAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 48
Option Explicit

' Private
Dim isAdd As Boolean
Dim iActionx As Integer
Dim ThisModule As String
Dim rs_Address As ADODB.Recordset
Dim rs_Contractor As ADODB.Recordset
Dim rs_ContractorType As ADODB.Recordset

Dim XCont As XArrayDB
Dim xService As XArrayDB

' Public
' Return value = {OK,CANCEL}
Public Retval As Integer

' Contractor information
Public sContractorName As Variant
Public sContractorService As Variant
Public sEquipmentName As String
Public sEquipmentNumber As String
Public mAddress As String
Public sContractorTypeLinkID As String


Private Sub btnCancel_Click()
    Retval = Cancel
    btnOK.Left = iActionx
    Hide

End Sub


Private Sub btnOK_Click()
Dim sError As String
    
    On Error Resume Next
    
  ' Validate this information
    sError = ValidateContractor()
    
    If Len(sError) = 0 Then
        'No validation errors
        sContractorName = dbContractorName.Columns(0).Value 'cboContractorName
        sContractorService = dbServiceType.Columns(0).Value 'cboServiceType
        sEquipmentName = Trim(txtUnitName.Text)
        sEquipmentNumber = Trim(txtUnitNumber.Text)
      ' If Len(Trim(txtAddressDetails.Text)) > 0 Then
      '     mAddress = Trim(txtAddressDetails.Text)
      ' Else
      '     mAddress = ""
      ' End If
    
        '   Tell the calling function everything is hunky dory
            Retval = ok
    
        '   Hide the form
        '   btnOK.left = iActionx
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If

exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".btnOK_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next
End Sub


Private Sub dbContractorName_Change()
dbContractorName.DataChanged = True
End Sub

Private Sub dbContractorName_ComboSelect(ByVal ColIndex As Integer)
Dim sAddress As String
Dim sContractorID As String
Dim cItem As TrueDBGrid80.ValueItem
Dim bGotOne As Boolean

    bGotOne = False
    
    sAddress = ""
    sContractorTypeLinkID = ""
    sContractorID = Trim$(dbContractorName.Columns(0).Value)
    If Not sContractorID = "" Then
        'rs_Contractor.AbsolutePosition = cboContractorName.ListIndex + 1
        rs_Address.Filter = "ContractorID=" & SqlChar(sContractorID)
        If rs_Address.RecordCount > 0 Then
            If Not IsNull(rs_Address.Fields("Address1").Value) Then
               sAddress = Trim$(rs_Address.Fields("Address1").Value)
            End If
            If Not IsNull(rs_Address.Fields("Address2").Value) Then
               If Len(sAddress) > 0 Then sAddress = sAddress & vbCrLf
               sAddress = sAddress & Trim$(rs_Address.Fields("Address2").Value)
            End If
            If Not IsNull(rs_Address.Fields("Address3").Value) Then
               If Len(sAddress) > 0 Then sAddress = sAddress & vbCrLf
               sAddress = sAddress & Trim$(rs_Address.Fields("Address3").Value)
            End If
            If Not IsNull(rs_Address.Fields("State").Value) Then
               If Len(sAddress) > 0 Then sAddress = sAddress & vbCrLf
               sAddress = sAddress & Trim$(rs_Address.Fields("State").Value)
            End If
            If Not IsNull(rs_Address.Fields("Country").Value) Then
               If Len(sAddress) > 0 Then sAddress = sAddress & vbCrLf
               sAddress = sAddress & Trim$(rs_Address.Fields("Country").Value)
            End If
            If Not IsNull(rs_Address.Fields("PostCode").Value) Then
               If Len(sAddress) > 0 Then sAddress = sAddress & vbCrLf
               sAddress = sAddress & Trim$(rs_Address.Fields("PostCode").Value)
            End If
        End If
        
        rs_ContractorType.Filter = "ContractorID = " & SqlChar(sContractorID)
        
        dbServiceType.Columns(0).ValueItems.Clear
        Set cItem = New TrueDBGrid80.ValueItem
        If rs_ContractorType.RecordCount > 0 Then
            rs_ContractorType.MoveFirst
            Do While Not rs_ContractorType.EOF
                cItem.Value = rs_ContractorType!ContractorTypeID
                cItem.DisplayValue = rs_ContractorType!ContractorType
                dbServiceType.Columns(0).ValueItems.Add cItem
                rs_ContractorType.MoveNext
            Loop
        End If
        
        Set xService = New XArrayDB
        xService.ReDim 0, 0, 0, 0
        If dbServiceType.Columns(0).ValueItems.Count = 1 Then
            xService(0, 0) = dbServiceType.Columns(0).ValueItems(0).Value
            bGotOne = True
        End If
        Set dbServiceType.Array = xService
        dbServiceType.Rebind 'fresh
        
        If bGotOne Then
            Call dbServiceType_ComboSelect(0)
        End If
    End If
    
    txtAddressDetails.Text = sAddress
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cboContractorName_Click"
    Resume Next 'Exit Sub
End Sub

Private Sub dbServiceType_Change()
dbServiceType.DataChanged = True
End Sub

Private Sub dbServiceType_ComboSelect(ByVal ColIndex As Integer)
Dim sServiceID As String

    'rs_ContractorType.AbsolutePosition = cboServiceType.ListIndex + 1
    sServiceID = dbServiceType.Columns(0).Value
    If sServiceID <> "" Then
        rs_ContractorType.MoveFirst
        rs_ContractorType.Find "ContractorTypeID = " & SqlChar(sServiceID)
        If Not rs_ContractorType.EOF Then
            sContractorTypeLinkID = rs_ContractorType!ContractorTypeLinkID
        End If
    End If
End Sub

Private Sub Form_Activate()
Dim N As Integer
    
    On Error Resume Next
    'dbServiceType.ZOrder
    
    dbContractorName_ComboSelect 0
    xService(0, 0) = sContractorService
    dbServiceType.Rebind
    DoEvents
    dbContractorName.SetFocus
  
   'dbServiceType.Refresh
    
   If Err.Number <> 0 Then
      Err.Clear
      txtContractorName.SetFocus
      If Err.Number <> 0 Then
         Err.Clear
         txtUnitName.SetFocus
      End If
   End If
End Sub


Private Sub Form_Load()
Dim sSQL As String
 
   FontFormControls Me
    Retval = Cancel
 
    'Load contractor and service type combos
    SetupCombos
    
    'setup contractors address
    sSQL = "SELECT ContractorID, Address1, Address2, Address3, State, Country, PostCode " _
        & " FROM LU_MasterContractors "
        '& " WHERE DataSourceID = " & SqlChar(Cur_DataSource)
    Set rs_Address = New ADODB.Recordset
    rs_Address.CursorLocation = adUseClient
    RWEB_Open
    rs_Address.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_Address.ActiveConnection = Nothing
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume Next
  
End Sub


Private Sub Form_Unload(Cancel As Integer)
  
    On Error Resume Next
    
    If Not (rs_Address Is Nothing) Then
        If rs_Address.State <> adStateClosed Then
            rs_Address.Close
        End If
        Set rs_Address = Nothing
    End If
  
    If Not (rs_Contractor Is Nothing) Then
        If rs_Contractor.State <> adStateClosed Then
            rs_Contractor.Close
        End If
        Set rs_Contractor = Nothing
    End If
  
    If Not (rs_ContractorType Is Nothing) Then
        If rs_ContractorType.State <> adStateClosed Then
            rs_ContractorType.Close
        End If
        Set rs_ContractorType = Nothing
    End If
  
End Sub


Private Sub txtUnitName_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtUnitName, 50)
    End If
End Sub


Private Sub txtUnitNumber_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    Else
        'Call TruncateField(txtUnitNumber, 25)
    End If
End Sub


Public Sub InitialiseAdd()
    
    'We're adding a new contractor
    Retval = ok
    isAdd = True
    btnOK.Caption = "Add"
    iActionx = btnOK.Left
    btnCancel.Visible = True
    
    frmContractorsAE.Caption = "Add New Contractor Record"
    
    'Display the initial information on the form
    'cboContractorName.ListIndex = -1
    'cboServiceType.ListIndex = -1
    txtUnitName.Text = ""
    txtUnitNumber.Text = ""
    txtAddressDetails.Text = ""
    
    Set XCont = New XArrayDB
    XCont.ReDim 0, 0, 0, 0
    Set dbContractorName.Array = XCont
    dbContractorName.Rebind 'fresh
    
    Set xService = New XArrayDB
    xService.ReDim 0, 0, 0, 0
    Set dbServiceType.Array = xService
    dbServiceType.Rebind 'fresh
    ControlsChanged Me, True
    'xCentre Me
   
   txtContractorName.Enabled = False
   txtContractorName.Visible = False
   
   txtServiceType.Enabled = False
   txtServiceType.Visible = False
   
End Sub


Public Sub InitialiseEdit()
Dim i As Long
Dim sAddress As String
    
    On Error Resume Next
    
    'We're editing an existing contractor
    Retval = ok
    isAdd = False
    btnOK.Caption = "OK"
    iActionx = btnOK.Left
    'btnOK.left = (frmContractorsAE.width - btnOK.width) / 2
    btnCancel.Visible = True
    frmContractorsAE.Caption = "Edit Existing Contractor Record"
    
'    dbContractorName.Enabled = False
'    dbServiceType.Enabled = False
    
'    dbContractorName.Columns(0).BackColor = vbButtonFace
'    dbServiceType.Columns(0).BackColor = vbButtonFace
    
    'Display the initial information on the form
    'If Not IsNull(sContractorName) And cboContractorName.ListCount > 0 Then
    '    For i = 0 To cboContractorName.ListCount - 1
    '        If cboContractorName.Column(0, i) = sContractorName Then
    '            cboContractorName.ListIndex = i
    '            Exit For
    '        End If
    '    Next
    'End If
    
    Set XCont = New XArrayDB
    XCont.ReDim 0, 0, 0, 0
    XCont(0, 0) = sContractorName
    Set dbContractorName.Array = XCont
    dbContractorName.Rebind 'fresh
    
    Set xService = New XArrayDB
    xService.ReDim 0, 0, 0, 0
    xService(0, 0) = sContractorService
    Set dbServiceType.Array = xService
    dbServiceType.Rebind 'fresh
    
    'If Not IsNull(sContractorService) And cboServiceType.ListCount > 0 Then
    '    For i = 0 To cboServiceType.ListCount - 1
    '        If cboServiceType.Column(0, i) = sContractorService Then
    '            cboServiceType.ListIndex = i
    '            Exit For
    '        End If
    '    Next
    'End If
      
    txtUnitName.Text = sEquipmentName
    txtUnitNumber.Text = sEquipmentNumber
    
    sAddress = ""
    If Not IsNull(sContractorName) Then
        rs_Address.Filter = "[ContractorID]=" & SqlChar(sContractorName)
        If rs_Address.RecordCount > 0 Then
            If Not IsNull(rs_Address!Address1) Then sAddress = rs_Address!Address1
            If Not IsNull(rs_Address!Address2) Then sAddress = sAddress & vbCrLf & Trim(rs_Address!Address2)
            If Not IsNull(rs_Address!Address3) Then sAddress = sAddress & vbCrLf & Trim(rs_Address!Address3)
            If Not IsNull(rs_Address!State) Then sAddress = sAddress & vbCrLf & Trim(rs_Address!State)
            If Not IsNull(rs_Address!Country) Then sAddress = sAddress & vbCrLf & Trim(rs_Address!Country)
            If Not IsNull(rs_Address!PostCode) Then sAddress = sAddress & vbCrLf & Trim(rs_Address!PostCode)
        End If
    End If
    
    txtAddressDetails.Text = sAddress
    
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      txtContractorName.Move dbContractorName.Left, dbContractorName.Top, dbContractorName.Width
      txtServiceType.Move dbServiceType.Left, dbServiceType.Top, dbServiceType.Width
       
      txtContractorName.Text = dbContractorName.Text
      txtServiceType.Text = dbServiceType.Text
      
      txtContractorName.Enabled = True
      txtContractorName.Visible = True
      txtServiceType.Enabled = True
      txtServiceType.Visible = True
      
      dbContractorName.Enabled = False
      dbContractorName.Visible = False
      dbServiceType.Enabled = False
      dbServiceType.Visible = False
   Else
      txtContractorName.Enabled = False
      txtContractorName.Visible = False
      txtServiceType.Enabled = False
      txtServiceType.Visible = False
   End If
   
    ControlsChanged Me, False

exit_sub:
   'Security
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
   Resume Next

End Sub


Private Sub SetupCombos()
Dim sSQL As String
'Dim sAddress As String
Dim cItem As TrueDBGrid80.ValueItem
     
    On Error GoTo err_handler
    
    InitGridCombo dbContractorName
    InitGridCombo dbServiceType
    
    'Set contractors name and address columns
    sSQL = "SELECT DISTINCT mc.ContractorID, mc.ContractorName " _
        & " FROM (LU_MasterContractors mc INNER JOIN LU_ContractorTypeLink ctl ON mc.ContractorID = ctl.ContractorID) "
        '& " WHERE mc.DataSourceID = " & SqlChar(Cur_DataSource)
    sSQL = sSQL & " ORDER BY mc.ContractorName "
    
    Set rs_Contractor = New ADODB.Recordset
    rs_Contractor.CursorLocation = adUseClient
    RWEB_Open
    rs_Contractor.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_Contractor.ActiveConnection = Nothing
    RWEB_Close
    
    'cboContractorName.Clear
    'If rs_Contractor.RecordCount > 0 Then
    '    cboContractorName.Column() = rs_Contractor.GetRows
    'End If
    
    dbContractorName.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_Contractor.RecordCount > 0 Then
        rs_Contractor.MoveFirst
        Do While Not rs_Contractor.EOF
            cItem.Value = rs_Contractor!ContractorID
            cItem.DisplayValue = rs_Contractor!contractorName
            dbContractorName.Columns(0).ValueItems.Add cItem
            rs_Contractor.MoveNext
        Loop
    End If
    
    'rs.Close
    
    sSQL = "SELECT ct.ContractorTypeID, ct.ContractorType, ctl.ContractorTypeLinkID, ctl.ContractorID " _
        & " FROM LU_ContractorTypes ct, LU_ContractorTypeLink ctl " _
        & " WHERE ct.ContractorTypeID = ctl.ContractorTypeID "
        '&" AND ct.DataSourceID = " & SqlChar(Cur_DataSource) _
    ssql=ssql & " ORDER BY ct.ContractorType"
    Set rs_ContractorType = New ADODB.Recordset
    rs_ContractorType.CursorLocation = adUseClient
    RWEB_Open
    rs_ContractorType.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_ContractorType.ActiveConnection = Nothing
    RWEB_Close
    
    'cboServiceType.Clear
    'If rs_ContractorType.RecordCount > 0 Then
    '    cboServiceType.Column() = rs_ContractorType.GetRows
    'End If

    dbServiceType.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_ContractorType.RecordCount > 0 Then
        rs_ContractorType.MoveFirst
        Do While Not rs_ContractorType.EOF
            cItem.Value = rs_ContractorType!ContractorTypeID
            cItem.DisplayValue = rs_ContractorType!ContractorType
            dbServiceType.Columns(0).ValueItems.Add cItem
            rs_ContractorType.MoveNext
        Loop
    End If

    'rs.Close
    'Set rs = Nothing

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".setupcombos"
    Resume exit_sub

End Sub


Private Function ValidateContractor() As String
    
    On Error Resume Next
    ValidateContractor = ""
    
    'Mandatory fields
    If IsNull(dbContractorName.Columns(0).Value) Then 'cboContractorName) Then
        ValidateContractor = "Contractor" & VMANDATORY
        Call MoveToTextBox(dbContractorName) 'cboContractorName)
    ElseIf (dbContractorName.Columns(0).Value = "") Then 'cboContractorName) Then
        ValidateContractor = "Contractor" & VMANDATORY
        Call MoveToTextBox(dbContractorName) 'cboContractorName)
    ElseIf IsNull(dbServiceType.Columns(0).Value) Then 'cboServiceType) Then
        ValidateContractor = "Service Type" & VMANDATORY
        Call MoveToTextBox(dbServiceType) 'cboServiceType)
    ElseIf (dbServiceType.Columns(0).Value = "") Then 'cboServiceType) Then
        ValidateContractor = "Service Type" & VMANDATORY
        Call MoveToTextBox(dbServiceType) 'cboServiceType)
    End If
    
    'If Not (Len(txtAddressDetails.Text) > 0) Then
    '    mAddress = "<none>"
    'End If
    
End Function
