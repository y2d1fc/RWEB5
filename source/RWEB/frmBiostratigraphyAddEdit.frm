VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmBiostratigraphyAddEdit 
   Caption         =   "Biostratigraphy Add / Edit"
   ClientHeight    =   5400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11040
   LinkTopic       =   "Form1"
   ScaleHeight     =   5400
   ScaleWidth      =   11040
   StartUpPosition =   1  'CenterOwner
   Begin TrueDBGrid80.TDBGrid tdbgFormation 
      Height          =   1515
      Left            =   2590
      TabIndex        =   18
      Top             =   3135
      Visible         =   0   'False
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   2672
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Formation"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Actual MD"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "0.0"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Actual TVD"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "0.0"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Picks Based On"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Comments"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "User Set"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   953
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2593"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2514"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(15)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(20)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(3).Order=5"
      Splits(0)._ColumnProps(22)=   "Column(4).Width=2408"
      Splits(0)._ColumnProps(23)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(4)._WidthInPix=2328"
      Splits(0)._ColumnProps(25)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(4).Order=6"
      Splits(0)._ColumnProps(27)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(28)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(30)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(5).Order=7"
      Splits(0)._ColumnProps(32)=   "Column(6).Width=2566"
      Splits(0)._ColumnProps(33)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(6)._WidthInPix=2487"
      Splits(0)._ColumnProps(35)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(6).Order=3"
      Splits(0)._ColumnProps(37)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(7).AllowSizing=0"
      Splits(0)._ColumnProps(42)=   "Column(7)._ColStyle=8196"
      Splits(0)._ColumnProps(43)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(44)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(45)=   "Column(7).Order=8"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      Appearance      =   0
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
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
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=61,.parent=2,.namedParent=63"
      _StyleDefs(17)  =   "FilterBarStyle:id=64,.parent=1,.namedParent=66"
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
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=62,.parent=61"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=65,.parent=64"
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
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=56,.parent=11"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=53,.parent=12"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=54,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=55,.parent=15"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=60,.parent=11,.alignment=3,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=57,.parent=12,.alignment=3"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=58,.parent=13,.alignment=3"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=59,.parent=15"
      _StyleDefs(62)  =   "Named:id=29:Normal"
      _StyleDefs(63)  =   ":id=29,.parent=0"
      _StyleDefs(64)  =   "Named:id=30:Heading"
      _StyleDefs(65)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(66)  =   ":id=30,.wraptext=-1"
      _StyleDefs(67)  =   "Named:id=31:Footing"
      _StyleDefs(68)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(69)  =   "Named:id=32:Selected"
      _StyleDefs(70)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(71)  =   "Named:id=33:Caption"
      _StyleDefs(72)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(73)  =   "Named:id=34:HighlightRow"
      _StyleDefs(74)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(75)  =   "Named:id=35:EvenRow"
      _StyleDefs(76)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(77)  =   "Named:id=36:OddRow"
      _StyleDefs(78)  =   ":id=36,.parent=29"
      _StyleDefs(79)  =   "Named:id=63:RecordSelector"
      _StyleDefs(80)  =   ":id=63,.parent=30"
      _StyleDefs(81)  =   "Named:id=66:FilterBar"
      _StyleDefs(82)  =   ":id=66,.parent=29"
   End
   Begin VB.Frame Frame1 
      Caption         =   "Biostratigraphy"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4530
      Left            =   150
      TabIndex        =   9
      Top             =   135
      Width           =   10845
      Begin VB.CommandButton cmdShowFormation 
         Height          =   255
         Left            =   4920
         Picture         =   "frmBiostratigraphyAddEdit.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   2745
         UseMaskColor    =   -1  'True
         Width           =   255
      End
      Begin VB.TextBox txtLithoStratigraphy 
         Height          =   315
         Left            =   2445
         MaxLength       =   50
         TabIndex        =   5
         Top             =   2700
         Width           =   2730
      End
      Begin VB.TextBox txtComments 
         Height          =   1230
         Left            =   2430
         MaxLength       =   150
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   3180
         Width           =   5820
      End
      Begin VB.TextBox txtReportDate 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   2430
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   300
         Width           =   1065
      End
      Begin VB.TextBox txtTopDepth 
         Height          =   315
         Left            =   2430
         TabIndex        =   1
         Top             =   780
         Width           =   1065
      End
      Begin VB.TextBox txtBottomDepth 
         Height          =   315
         Left            =   2430
         TabIndex        =   2
         Top             =   1260
         Width           =   1065
      End
      Begin VB.TextBox txtBiostatZone 
         Height          =   315
         Left            =   2430
         MaxLength       =   75
         TabIndex        =   3
         Top             =   1740
         Width           =   5820
      End
      Begin VB.TextBox txtAge 
         Height          =   315
         Left            =   2430
         MaxLength       =   50
         TabIndex        =   4
         Top             =   2220
         Width           =   5820
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Comment"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   3225
         Width           =   2205
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Report Date"
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   360
         Width           =   1965
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Top Depth (x)"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   840
         Width           =   1965
      End
      Begin VB.Label lblBottomDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Bottom Depth (x)"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   2205
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Biostrat Zone"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1800
         Width           =   2205
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Age"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   2265
         Width           =   2205
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Litho Stratigraphy"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   2745
         Width           =   2205
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3570
      TabIndex        =   8
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4935
      TabIndex        =   10
      Top             =   4800
      Width           =   1215
   End
End
Attribute VB_Name = "frmBiostratigraphyAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Public Retval As Integer
Public sFTAuto As String
Public bKeepopenFormation As Boolean
Private mvarUserSetID As Long

Dim cu As UOM


Private lOldButtonLeft As Long

Public Property Let UserSetID(vData As Long)
    mvarUserSetID = vData
End Property
Public Property Get UserSetID() As Long
     UserSetID = mvarUserSetID
End Property

Public Sub Initialise()
    Dim i As Integer

    'xCentre Me

End Sub

Public Sub InitialiseAdd()
   Initialise

   Me.Caption = "Add Biostratigraphy Interval"
   btnOK.Caption = "Add"
   btnCancel.Visible = True
   ControlsChanged Me, True
   'lOldButtonLeft = btnOK.left

End Sub

Public Sub InitialiseEdit()
   Initialise

   If bWriteOK Then
      Me.Caption = "Edit Biostratigraphy Interval"
   Else
      Me.Caption = "View Biostratigraphy Interval"
   End If

   btnOK.Caption = "OK"
   btnCancel.Visible = True
   ControlsChanged Me, False
   'lOldButtonLeft = btnOK.left
End Sub

Private Function ValidateInterval()
    Dim sValidate As String
    Dim i As Integer
    Dim sNAmes As Variant

    sValidate = ""
    ValidateInterval = False

    ' Interval* fields  are mandatory
    If Not (IsValidDouble(txtTopDepth.Text)) Or Len(txtTopDepth.Text) = 0 Then
            sValidate = "Top_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtTopDepth)
            GoTo ValidationError
    End If
    If Not (IsValidDouble(txtBottomDepth.Text)) Or Len(txtBottomDepth.Text) = 0 Then
            sValidate = "Bottom_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtBottomDepth)
            GoTo ValidationError
    End If
    
    
    
    


    ValidateInterval = True
Exit Function


ValidationError:
    ' A validation error has occurred
     MsgBox (VERRORMSG & sValidate)
    ValidateInterval = False

End Function

Private Sub btnCancel_Click()
    Retval = Cancel
    'btnOK.left = lOldButtonLeft
    Hide

End Sub

Private Sub btnOK_Click()



    If Not IsNumeric(txtTopDepth.Text) Then
           MsgBox "Please enter numeric value for Interval Top Depth.", 48, "Numeric Error"
           Me!txtTopDepth.SetFocus
           Exit Sub
    End If

    If Not IsNumeric(txtBottomDepth.Text) Then
           MsgBox "Please enter numeric value for Interval Bottom Depth.", 48, "Numeric Error"
           Me!txtBottomDepth.SetFocus
           Exit Sub
    End If
    
    If CDbl(txtBottomDepth.Text) < CDbl(txtTopDepth.Text) Then
           MsgBox "Interval Bottom Depth must be the same or larger than Interval Top Depth.", 48, "Message Error"
           Me!txtBottomDepth.SetFocus
           Exit Sub
    End If
    
    If txtBiostatZone.Text = "" Then
           MsgBox "Please enter information for Biostrat Zone.", , "Entry Error"
           Me!txtBiostatZone.SetFocus
           Exit Sub
    End If
    
    

    If ValidateInterval Then
        'btnOK.left = lOldButtonLeft
        Retval = ok
        Hide
    End If

End Sub


'Private Sub btnQuery_Click()
'On Error GoTo err_handler
'
''Dim dbBiostratigraphy As DAO.Database
'Dim rsBiostratigraphy As ADODB.Recordset
'Dim i As Integer
'Dim sMsg
'Dim sTopDepth, sBottomDepth As String
'Dim sSql As String
'Dim vDepth As Variant
'
'
'
'    'This procedure queries the Cuttings Header Table and extracts the Min
'    'and Max data for Calcite, Dolomite and the QFT data if Any.
'    'It then concatenates the results and places the range in each
'    'respective text box on the form.
'
'    vDepth = cu.storeY("Cuttings_Description_Header_Table", _
'      "Interval_Top_Depth", txtTopDepth.Text)
'    sTopDepth = IIf(IsNull(vDepth), "0", Format(vDepth, "0.00"))
'
'    vDepth = cu.storeY("Cuttings_Description_Header_Table", _
'      "Interval_Bottom_Depth", txtBottomDepth.Text)
'    sBottomDepth = IIf(IsNull(vDepth), "1000000", Format(vDepth, "0.00"))
'
'    sSql = "SELECT MIN(Cuttings_Description_Header_Table.Biostratigraphy_Ca) AS [Min_Cal], " _
'      & "MAX(Cuttings_Description_Header_Table.Biostratigraphy_Ca) AS [Max_Cal], " _
'      & "MIN(Cuttings_Description_Header_Table.Biostratigraphy_mg) AS [Min_Dol], " _
'      & "MAX(Cuttings_Description_Header_Table.Biostratigraphy_mg) AS [Max_Dol], " _
'      & "MIN(Cuttings_Description_Header_Table.QFT) AS [Min_QFT], " _
'      & "MAX(Cuttings_Description_Header_Table.QFT) AS [Max_QFT] " _
'      & " FROM (Morning_Report_Table INNER JOIN Cuttings_Description_Header_Table " _
'      & " ON Morning_Report_Table.HoleID = Cuttings_Description_Header_Table.HoleID) " _
'      & " WHERE (Cuttings_Description_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
'      & " AND (Cuttings_Description_Header_Table.Interval_Top_Depth >= " & sTopDepth & ") " _
'      & " AND (Cuttings_Description_Header_Table.Interval_Bottom_Depth <= " & sBottomDepth & ")"
'
'     Set rsBiostratigraphy = New ADODB.Recordset
'     rsBiostratigraphy.CursorLocation = adUseClient
'     RWEB_Open
'     rsBiostratigraphy.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'     Set rsBiostratigraphy.ActiveConnection = Nothing
'     RWEB_Close
'
'  ' Set dbBiostratigraphy = OpenDatabase(sdbpathname)
'    If Not Len(Trim(txtTopDepth.Text)) = 0 And Not Len(Trim(txtBottomDepth.Text)) = 0 Then
'        'Get Min Max Calcite data
'        'sMsg = "SELECT " _
'        '    & "Min(Biostratigraphy_Ca) AS [Min calcite], " _
'        '    & "Max(Biostratigraphy_Ca)AS [Max Calcite] " _
'        '    & "FROM Cuttings_Description_Header_Table WHERE " _
'        '    & "(([Well Sequence] = " & Str$(WellID) & ")" _
'        '    & " AND (Interval_Top_Depth >= " & txtTopDepth.Text & ")" _
'        '    & " AND (Interval_Bottom_Depth <= " & txtBottomDepth.Text & "))"
'
'    '    sMsg = " SELECT Min(Cuttings_Description_Header_Table.Biostratigraphy_Ca) AS [Min Cal], " _
'    '            & "Max(Cuttings_Description_Header_Table.Biostratigraphy_Ca) AS [Max Cal] " _
'    '            & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
'    '            & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
'    '            & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
'    '            & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
'    '            & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
'    '            Debug.Print sMsg
'    '    Set rsBiostratigraphy = dbBiostratigraphy.OpenRecordset(sMsg)
'    '    On Error Resume Next
'    '    rsBiostratigraphy.MoveFirst
'        If IsNull(rsBiostratigraphy.fields("Max_Cal").value) Or rsBiostratigraphy.fields("Max_Cal").value = 0 Then
'            i = MsgBox("No Data for Calcite in selected Interval . Continue?", _
'                vbYesNo + vbQuestion, "No data")
'            If i = vbYes Then
'                txtBiostatZone.Text = "No Valid Data"
'    '            rsBiostratigraphy.Close
'            Else
'                rsBiostratigraphy.Close
'                Set rsBiostratigraphy = Nothing
'    '           dbBiostratigraphy.Close
'                Exit Sub
'            End If
'        Else
'            txtBiostatZone.Text = rsBiostratigraphy.fields("Min_Cal").value _
'                    & " - " & rsBiostratigraphy.fields("Max_Cal").value & " %"
'        End If
'
'        'Get Min Max Dolomite Data
'        'sMsg = " SELECT Min(Cuttings_Description_Header_Table.Biostratigraphy_mg) AS [Min Dol], " _
'        '        & "Max(Cuttings_Description_Header_Table.Biostratigraphy_mg) AS [Max Dol]" _
'        '        & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
'        '        & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
'        '        & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
'        '        & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
'        '        & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
'
'        'Set rsBiostratigraphy = dbBiostratigraphy.OpenRecordset(sMsg)
'
'        If IsNull(rsBiostratigraphy.fields("Max_Dol").value) Or rsBiostratigraphy.fields("Max_Dol").value = 0 Then
'            i = MsgBox("No Data for Dolomite in selected Interval . Continue?", _
'                vbYesNo + vbQuestion, "No data")
'            If i = vbYes Then
'                txtAge.Text = "No Valid Data"
'         '      rsBiostratigraphy.Close
'            Else
'                rsBiostratigraphy.Close
'          '     dbBiostratigraphy.Close
'                Set rsBiostratigraphy = Nothing
'                Exit Sub
'            End If
'        Else
'            txtAge.Text = rsBiostratigraphy.fields("Min_Dol").value _
'                    & " - " & rsBiostratigraphy.fields("Max_Dol").value & " %"
'        End If
'
'       'Get Min Max QFT Data
'       ' sMsg = " SELECT Min(Cuttings_Description_Header_Table.[QFT]) AS [Min QFT], " _
'       '         & "Max(Cuttings_Description_Header_Table.[QFT]) AS [Max QFT]" _
'       '         & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
'       '         & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
'       '         & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
'       '         & " AND ((Cuttings_Description_Header_Table.[QFT])<> 0)" _
'       '         & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
'       '         & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
'
'       ' Set rsBiostratigraphy = dbBiostratigraphy.OpenRecordset(sMsg)
'
'        If IsNull(rsBiostratigraphy.fields("Max_QFT").value) Or rsBiostratigraphy.fields("Max_QFT").value = 0 _
'          Or rsBiostratigraphy.fields("Min_QFT").value = 0 _
'        Then
'            i = MsgBox("No Data for QFT in selected Interval.", _
'                vbOKOnly + vbInformation, "No data")
'                txtComments.Text = "No Valid Data"
'                rsBiostratigraphy.Close
'                Set rsBiostratigraphy = Nothing
'            '   dbBiostratigraphy.Close
'                Exit Sub
'        Else
'            txtComments.Text = rsBiostratigraphy.fields("Min_QFT").value _
'                    & " - " & rsBiostratigraphy.fields("Max_QFT").value & " %"
'        End If
'
'
'      ' rsBiostratigraphy.Close
'    Else
'        i = MsgBox("Enter a Top and Bottom Interval First.", vbOKOnly + vbExclamation, "Error")
'        'rsBiostratigraphy.Close
'        'dbBiostratigraphy.Close
'        If Not rsBiostratigraphy Is Nothing Then
'          rsBiostratigraphy.Close
'          Set rsBiostratigraphy = Nothing
'          Exit Sub
'        End If
'    End If
'
'    If Not rsBiostratigraphy Is Nothing Then
'      ' dbBiostratigraphy.Close
'        rsBiostratigraphy.Close
'        Set rsBiostratigraphy = Nothing
'    End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".btnQuery_Click"
'  Resume Next 'exit_sub
'
'End Sub

Private Sub tdbgFormation_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   
   If (Not bWriteOK) Or (Not modMain.blnWriteCoring) Then Exit Sub
   
   txtLithoStratigraphy = Trim(tdbgFormation.Columns(1))
   sFTAuto = tdbgFormation.Columns(0)
   If Len(tdbgFormation.Columns(7)) = 0 Then
        mvarUserSetID = 0
   Else
        mvarUserSetID = CLng(tdbgFormation.Columns(7))
   End If
   If Not bKeepopenFormation Then
     txtLithoStratigraphy.SetFocus
     txtLithoStratigraphy_Click
   Else
     bKeepopenFormation = False
   End If
   
End Sub


Private Sub tdbgFormation_SelChange(Cancel As Integer)
  tdbgFormation.SetFocus
End Sub

Private Sub cmdShowFormation_Click()
  If tdbgFormation.Visible Then
    tdbgFormation.Visible = False
  Else
    tdbgFormation.Visible = True
    tdbgFormation.SetFocus
  End If
End Sub

Private Sub Form_Activate()
    txtTopDepth.SetFocus
End Sub

Private Sub Form_Load()
   FontFormControls Me

   Set cu = New PDSIUOM.UOM
   cu.Load cnRweb.connectionString, Cur_DisplayUnit
   LockFormControls Me
   btnCancel.Enabled = True
   
   bKeepopenFormation = True
   
   tdbgFormation.Array = frmBiostratigraphy.Xformation
   tdbgFormation.Refresh
   'TDBDDFormations.RecordSelectors = False

End Sub

Private Sub txtBottomDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtBiostatZone_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtBiostatZone, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtAge_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtAge, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub



Private Sub txtComments_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtComments, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtLithoStratigraphy_Click()
   tdbgFormation.Visible = False
End Sub

Private Sub txtTopDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


