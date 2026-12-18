VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmBitRunSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Bit Run"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6105
   Icon            =   "frmBitRunSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   6105
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnOk 
      Caption         =   "Ok"
      Height          =   375
      Left            =   540
      TabIndex        =   1
      Top             =   3990
      Width           =   1305
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1860
      TabIndex        =   2
      Top             =   3990
      Width           =   1305
   End
   Begin TrueDBGrid80.TDBGrid dbBitRun 
      Height          =   3735
      Left            =   90
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   90
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   6588
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "BitRunID"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Bit Run #"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Bit Size (x)"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Depth In (x)"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Depth Out (x)"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).ScrollBars=   2
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2037"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1958"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=0"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=2011"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1931"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=2"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=2646"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2566"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=2"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=2275"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2196"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=2"
      Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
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
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=48,.parent=11,.alignment=0,.locked=0"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=45,.parent=12,.alignment=3"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=46,.parent=13,.alignment=3"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=47,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=44,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=41,.parent=12,.alignment=3"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=42,.parent=13,.alignment=3"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=43,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=56,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=53,.parent=12,.alignment=3"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=54,.parent=13,.alignment=3"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=55,.parent=15"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=60,.parent=11,.alignment=1,.locked=0"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=57,.parent=12,.alignment=3"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=58,.parent=13,.alignment=3"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=59,.parent=15"
      _StyleDefs(50)  =   "Named:id=29:Normal"
      _StyleDefs(51)  =   ":id=29,.parent=0"
      _StyleDefs(52)  =   "Named:id=30:Heading"
      _StyleDefs(53)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(54)  =   ":id=30,.wraptext=-1"
      _StyleDefs(55)  =   "Named:id=31:Footing"
      _StyleDefs(56)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(57)  =   "Named:id=32:Selected"
      _StyleDefs(58)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(59)  =   "Named:id=33:Caption"
      _StyleDefs(60)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(61)  =   "Named:id=34:HighlightRow"
      _StyleDefs(62)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(63)  =   "Named:id=35:EvenRow"
      _StyleDefs(64)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(65)  =   "Named:id=36:OddRow"
      _StyleDefs(66)  =   ":id=36,.parent=29"
      _StyleDefs(67)  =   "Named:id=63:RecordSelector"
      _StyleDefs(68)  =   ":id=63,.parent=30"
      _StyleDefs(69)  =   "Named:id=66:FilterBar"
      _StyleDefs(70)  =   ":id=66,.parent=29"
   End
End
Attribute VB_Name = "frmBitRunSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public RetOK As Boolean
Public BitRunID As String
Private cu As PDSIUOM.UOM
Private XBitData As XArrayDB


Private Sub btnCancel_Click()
   RetOK = False
   BitRunID = ""
   Unload Me
End Sub


Private Sub btnOK_Click()
   BitRunID = dbBitRun.Columns(0)
   RetOK = True
   Unload Me
End Sub


Private Sub Form_Load()
   
   FontFormControls Me
   LockFormControls Me
   btnCancel.Enabled = True
   
   RetOK = False
   BitRunID = ""

   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   LoadBitData
   
End Sub


Private Sub LoadBitData()
Dim ors As ADODB.Recordset
Dim sSql As String
Dim i As Integer
Dim sFmtBit As String

   On Error GoTo err_handler
    
   sSql = "SELECT BitRun_ID, BitRunNo, BitSize, DepthIn, DepthOut " _
       & " FROM BitRunData " _
       & " WHERE Hole_ID = " & SqlChar(Current.Well.HoleID) _
       & " ORDER BY DateIn,BitRunNo "
    
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.CursorLocation = adUseClient
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
    
   dbBitRun.Columns(2).Caption = Replace(dbBitRun.Columns(2).Caption, "(x", "(" & cu.Label("BitRunData", "BitSize"))
   If cu.Label = "mm" Then
      sFmtBit = "0"
   Else
      sFmtBit = "0.000"
   End If
   dbBitRun.Columns(3).Caption = Replace(dbBitRun.Columns(3).Caption, "(x", "(" & cu.Label("BitRunData", "DepthIn"))
   dbBitRun.Columns(4).Caption = Replace(dbBitRun.Columns(4).Caption, "(x", "(" & cu.Label("BitRunData", "DepthOut"))
    
   Set XBitData = New XArrayDB
   XBitData.ReDim 0, 0, 0, 4
   
   Set dbBitRun.Array = XBitData
   
   i = 0
   If Not ors.EOF Then
      ors.MoveFirst
      While Not ors.EOF
         XBitData(i, 0) = ors.fields("BitRun_ID").value
         XBitData(i, 1) = ors.fields("BitRunNo").value
         XBitData(i, 2) = Format$(cu.getX("BitRunData", "BitSize", ors.fields("BitSize").value), sFmtBit)
         XBitData(i, 3) = Format$(cu.getX("BitRunData", "DepthIn", ors.fields("DepthIn").value), "0.0")
         XBitData(i, 4) = Format$(cu.getX("BitRunData", "DepthOut", ors.fields("DepthOut").value), "0.0")
         
         ors.MoveNext
         
         If Not ors.EOF Then
            i = i + 1
            XBitData.AppendRows 1
         End If
      Wend
   End If
   
   dbBitRun.ReBind
    
exit_sub:
   ReleaseObject ors
   RWEB_Close
   Exit Sub
   
err_handler:
   
   LogError Err.Number, Err.Description, Me.Name & ".LoadBitData"
   Resume exit_sub
End Sub


Private Sub Form_Resize()
   btnOK.Top = Me.ScaleHeight - btnOK.Height - (Screen.TwipsPerPixelY * 6)
   btnOK.Left = (Me.ScaleWidth - btnOK.Width - btnCancel.Width - (Screen.TwipsPerPixelX * 8)) / 2
   
   btnCancel.Top = btnOK.Top
   btnCancel.Left = btnOK.Left + btnOK.Width + (Screen.TwipsPerPixelX * 8)
   
   dbBitRun.Top = (Screen.TwipsPerPixelY * 6)
   dbBitRun.Left = (Screen.TwipsPerPixelX * 6)
   dbBitRun.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 12)
   
   dbBitRun.Height = btnOK.Top - dbBitRun.Top - (Screen.TwipsPerPixelY * 8)
   
End Sub


Private Sub Form_Unload(Cancel As Integer)
   ReleaseObject cu
   ReleaseObject XBitData
End Sub
