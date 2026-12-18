VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmPOBListAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Personnel Add / Edit"
   ClientHeight    =   4785
   ClientLeft      =   2115
   ClientTop       =   2070
   ClientWidth     =   5895
   HelpContextID   =   49
   Icon            =   "POBLSTAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4785
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      CausesValidation=   0   'False
      Height          =   375
      Left            =   3120
      TabIndex        =   18
      Top             =   4290
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add"
      Default         =   -1  'True
      Height          =   375
      Left            =   1680
      TabIndex        =   17
      Top             =   4290
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Personnel Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4035
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   5415
      Begin VB.TextBox txtOrder 
         Height          =   315
         Left            =   1200
         TabIndex        =   16
         ToolTipText     =   "Used when ordering Personnel with same position"
         Top             =   3570
         Width           =   705
      End
      Begin VB.TextBox txtFirstName 
         Height          =   315
         Left            =   1200
         MaxLength       =   25
         TabIndex        =   4
         Top             =   660
         Width           =   3975
      End
      Begin VB.TextBox txtSurname 
         Height          =   315
         Left            =   1200
         MaxLength       =   25
         TabIndex        =   2
         Top             =   300
         Width           =   3975
      End
      Begin VB.TextBox txtComments 
         Height          =   975
         Left            =   1200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   2460
         Width           =   3975
      End
      Begin MSComCtl2.DTPicker dtpDateOffRig 
         Height          =   315
         Left            =   1200
         TabIndex        =   12
         ToolTipText     =   "Tick checkbox to select date"
         Top             =   2100
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   66125825
         CurrentDate     =   36732
      End
      Begin MSComCtl2.DTPicker dtpDateOnRig 
         Height          =   315
         Left            =   1200
         TabIndex        =   10
         Top             =   1740
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         _Version        =   393216
         Format          =   66125825
         CurrentDate     =   36732
      End
      Begin TrueDBGrid80.TDBGrid dbCompany 
         Height          =   315
         Left            =   1200
         TabIndex        =   6
         Top             =   1020
         Width           =   3975
         _ExtentX        =   7011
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
      Begin TrueDBGrid80.TDBGrid dbPosition 
         Height          =   315
         Left            =   1200
         TabIndex        =   8
         Top             =   1380
         Width           =   3975
         _ExtentX        =   7011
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
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Position Order"
         Height          =   195
         Left            =   105
         TabIndex        =   15
         Top             =   3630
         Width           =   990
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Surname"
         Height          =   195
         Left            =   465
         TabIndex        =   1
         Top             =   360
         Width           =   630
      End
      Begin VB.Label label16 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Date Off Rig"
         Height          =   195
         Left            =   210
         TabIndex        =   11
         Top             =   2130
         Width           =   885
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Date On Rig"
         Height          =   195
         Left            =   210
         TabIndex        =   9
         Top             =   1800
         Width           =   885
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Position"
         Height          =   195
         Left            =   540
         TabIndex        =   7
         Top             =   1440
         Width           =   555
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Company"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "First Name"
         Height          =   195
         Left            =   345
         TabIndex        =   3
         Top             =   720
         Width           =   750
      End
   End
End
Attribute VB_Name = "frmPOBListAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Const sDATEFORMAT = "dd/mm/yyyy"
Private bUpdateDate
Dim isAdd As Boolean
' Return value = {OK,CANCEL}
Public Retval As Integer
Public dDate As Date
Public sSName As String
Public sFName As String
Public sCompany As Variant
Public sPosition As Variant
Public dDateOn As Variant    'so we can use null
Public dDateOff As Variant   'values here
Public mComments As String
Public vSeq As Variant

Dim xCompany As XArrayDB
Dim xPosition As XArrayDB


Private Sub cmdAdd_Click()
Dim sError As String
    
    On Error GoTo err_handler
    
  ' Validate this information
    sError = ValidatePersonnel()
    If Len(sError) = 0 Then
        'No validation errors
        sSName = Trim(txtSurname.Text)
        sFName = Trim(txtFirstName.Text)
        'sCompany = cboCompany
        'sPosition = cboPosition
        
        sCompany = dbCompany.Columns(0).value
        sPosition = dbPosition.Columns(0).value
        
        dDateOn = dtpDateOnRig.value
        dDateOff = dtpDateOffRig.value
        mComments = Trim(txtComments.Text)
            
        vSeq = txtOrder.Text
        
        'Tell the calling function everything is hunky dory
        Retval = ok
    
        'Hide the form
        Hide
    Else
        MsgBox (VERRORMSG & sError)
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdAdd_Click"
    Resume exit_sub
  
End Sub


Private Sub cmdCancel_Click()
    Retval = Cancel
    Hide
End Sub


Private Sub dbCompany_Change()
dbCompany.DataChanged = True
End Sub

Private Sub dbPosition_Change()
dbPosition.DataChanged = True
End Sub

Private Sub dtpDateOffRig_Change()
dtpDateOffRig.DataChanged = True
End Sub

Private Sub dtpDateOnRig_Change()
dtpDateOnRig.DataChanged = True
End Sub

Private Sub Form_Activate()
    txtSurname.SetFocus
End Sub


Public Sub InitialiseAdd()

    On Error GoTo err_handler
  
    'We're adding a new People
    Retval = ok
    isAdd = True
    cmdAdd.Caption = "Add"
    frmPOBListAE.Caption = "Add Personnel"
   
    'Display the initial information on the form
    txtSurname.Text = ""
    txtFirstName.Text = ""
    
    xCompany(0, 0) = ""
    dbCompany.ReBind
    
    xPosition(0, 0) = ""
    dbPosition.ReBind
    
    dtpDateOnRig = Now()
    dtpDateOffRig = Empty
    txtComments.Text = ""
    
    txtOrder.Text = 0
    
    ControlsChanged Me, True
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseAdd"
    Resume exit_sub
    
End Sub


Public Sub InitialiseEdit()
Dim i As Long

    On Error GoTo err_handler
    
    'We're editing an existing Personnel Record
    Retval = ok
    isAdd = False
    cmdAdd.Caption = "OK"
    frmPOBListAE.Caption = "Edit Existing Personnel"
    
    txtSurname.Text = sSName
    txtFirstName.Text = sFName
    
    xPosition(0, 0) = sPosition
    dbPosition.ReBind
    
    xCompany(0, 0) = sCompany
    dbCompany.ReBind
   
    dtpDateOnRig = dDateOn
    dtpDateOffRig = IIf(IsNull(dDateOff), Empty, dDateOff)
    txtComments.Text = Trim(mComments)
    
   If Not IsNull(vSeq) Then
      txtOrder.Text = Format$(vSeq, "0")
   Else
      txtOrder.Text = ""
   End If
    
    ControlsChanged Me, False

exit_sub:
   'Security
   LockFormControls Me, "EDITWELL"
   cmdCancel.Enabled = True
   
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitialiseEdit"
    Resume exit_sub
    
End Sub


Private Function ValidatePersonnel()
    
    On Error GoTo err_handler
    
    ValidatePersonnel = ""
    
    'Mandatory fields
    If Not (Len(txtSurname.Text) > 0) Then
        ValidatePersonnel = "Personnel Surname" & VMANDATORY
        Call MoveToTextBox(txtSurname)
    ElseIf Not (Len(txtFirstName.Text) > 0) Then
        ValidatePersonnel = "Personnel First Name" & VMANDATORY
        Call MoveToTextBox(txtFirstName)
    ElseIf dbCompany.Columns(0).value = "" Then
        ValidatePersonnel = "Company" & VMANDATORY
        Call MoveToTextBox(dbCompany)
    ElseIf dbPosition.Columns(0).value = "" Then
        ValidatePersonnel = "Position" & VMANDATORY
        Call MoveToTextBox(dbPosition)
    'ElseIf (Len(txtDateOnRig.Text) > 0) Then
    '  If Not (IsValidDate(txtDateOnRig.Text)) Then
    '    ValidatePersonnel = "Date_On Rig " & VNOTDATE
    '    Call MoveToTextBox(txtDateOnRig)
    '  End If
    'ElseIf (Len(txtDateOffRig.Text) > 0) Then
    '    If Not (IsDate(txtDateOffRig.Text)) Then
    '        ValidatePersonnel = "Date_Off Rig " & VNOTDATE
    '        Call MoveToTextBox(txtDateOffRig)
    '    End If
    ElseIf Not (Len(txtComments.Text) > 0) Then
        txtComments.Text = sEmptyMemo
     
   'Check for numeric (long)
   ElseIf Not (IsValidLong(txtOrder.Text)) Then
      
      If (Len(txtOrder.Text) > 0) Then
         txtOrder.Text = Format$(CLng(val(txtOrder.Text)), "0")
      End If
   End If
    
exit_sub:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".ValidatePersonnel"
    Resume exit_sub
  
End Function


Private Sub Form_Load()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim cItem As TrueDBGrid80.ValueItem

   FontFormControls Me

    InitGridCombo dbCompany
    InitGridCombo dbPosition
    
    Set xCompany = New XArrayDB
    xCompany.ReDim 0, 0, 0, 0
    Set dbCompany.Array = xCompany
    dbCompany.ReBind
    
    Set xPosition = New XArrayDB
    xPosition.ReDim 0, 0, 0, 0
    Set dbPosition.Array = xPosition
    dbPosition.ReBind
    
    sSql = "SELECT ContractorID, ContractorName " _
        & "FROM LU_MasterContractors ORDER BY ContractorName "
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
   RWEB_Close
    
    Set cItem = New TrueDBGrid80.ValueItem
    dbCompany.Columns(0).ValueItems.Clear
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        Do While Not rs.EOF
            cItem.value = rs!ContractorID
            cItem.DisplayValue = rs!contractorName
            dbCompany.Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
    End If
    rs.Close
  
    sSql = "SELECT PositionID, PositionType " _
        & " FROM LU_Positions " _
        & "ORDER BY PositionType"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
  
    Set cItem = New TrueDBGrid80.ValueItem
    dbPosition.Columns(0).ValueItems.Clear
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        Do While Not rs.EOF
            cItem.value = rs!PositionID
            cItem.DisplayValue = rs!PositionType
            dbPosition.Columns(0).ValueItems.Add cItem
            rs.MoveNext
        Loop
    End If
    
    rs.Close
    Set rs = Nothing
    
    dtpDateOnRig.CustomFormat = "dd-MMM-yyyy"
    dtpDateOffRig.CustomFormat = "dd-MMM-yyyy"
    dtpDateOnRig.Format = dtpCustom
    dtpDateOffRig.Format = dtpCustom
    
    'xCentre Me
    
exit_sub:
   RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
    
End Sub


Private Sub txtFirstName_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        'reset field to original value
        Case vbKeyEscape
        '
        Case vbKeyReturn
            SendKeys "{TAB}"
        Case Else
            'Call TruncateField(txtFirstName, 25)
    End Select
    
End Sub


Private Sub txtFirstName_LostFocus()
Dim sTxt As String
    
    sTxt = txtFirstName.Text
    sTxt = Replace(sTxt, ".", " ")
    sTxt = Replace(sTxt, "  ", " ")
    sTxt = Replace(sTxt, ",", " ")
    sTxt = Replace(sTxt, "  ", " ")
    
    txtFirstName.Text = Trim(sTxt)
End Sub


Private Sub txtSurname_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        'reset field to original value
        Case vbKeyEscape
        '
        Case vbKeyReturn
            SendKeys "{TAB}"
        Case Else
            'Call TruncateField(txtSurname, 25)
    End Select
    
End Sub


Private Sub txtSurname_LostFocus()
Dim sTxt As String
    
    sTxt = txtSurname.Text
    sTxt = Replace(sTxt, ".", " ")
    sTxt = Replace(sTxt, "  ", " ")
    sTxt = Replace(sTxt, ",", " ")
    sTxt = Replace(sTxt, "  ", " ")
    
    txtSurname.Text = Trim(sTxt)
End Sub


