VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLOps 
   Caption         =   "Wireline Operations"
   ClientHeight    =   10380
   ClientLeft      =   1590
   ClientTop       =   1545
   ClientWidth     =   13875
   HelpContextID   =   41
   Icon            =   "WLOPS.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10380
   ScaleWidth      =   13875
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   6840
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLOPS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdLessons 
      Height          =   375
      Left            =   7230
      MaskColor       =   &H00FF00FF&
      Picture         =   "WLOPS.frx":06F7
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   375
      Left            =   7800
      TabIndex        =   3
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1560
      TabIndex        =   1
      Top             =   5880
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add..."
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   5880
      Width           =   1095
   End
   Begin TrueDBGrid80.TDBGrid dbgWLOps 
      Height          =   5295
      Left            =   90
      TabIndex        =   5
      Top             =   90
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   9340
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Date From"
      Columns(0).DataField=   "Event Date Time From"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Time From"
      Columns(1).DataField=   "Event Time From"
      Columns(1).NumberFormat=   "Short Time"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Time To"
      Columns(2).DataField=   "Event Time To"
      Columns(2).NumberFormat=   "Short Time"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Elapsed Time (x)"
      Columns(3).DataField=   "Elapsed Time"
      Columns(3).NumberFormat=   "General Number"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Type"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Event"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Event Description"
      Columns(6).DataField=   "Event Description"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1826"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1746"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Merge=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=2064"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1984"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=8193"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=1931"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=1852"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=8193"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=2328"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=2249"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=8193"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=1958"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=1879"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=131585"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=131585"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=6535"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=6456"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=8192"
      Splits(0)._ColumnProps(43)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(44)=   "Column(6).Order=7"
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
      HeadLines       =   2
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.alignment=2,.bold=0,.fontsize=825"
      _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.alignment=2,.bold=-1,.fontsize=825"
      _StyleDefs(11)  =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(20)  =   "RecordSelectorStyle:id=107,.parent=2,.namedParent=109"
      _StyleDefs(21)  =   "FilterBarStyle:id=110,.parent=1,.namedParent=112"
      _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
      _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
      _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2,.alignment=2"
      _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
      _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
      _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
      _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
      _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
      _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
      _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
      _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=108,.parent=107"
      _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=111,.parent=110"
      _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=58,.parent=37,.alignment=2,.locked=-1"
      _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=55,.parent=38,.alignment=3"
      _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=56,.parent=39,.alignment=3"
      _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=57,.parent=41"
      _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=62,.parent=37,.alignment=2,.locked=-1"
      _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=38,.alignment=3"
      _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=39,.alignment=3"
      _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=41"
      _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=70,.parent=37,.alignment=2,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=38,.alignment=3"
      _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=39,.alignment=3"
      _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=41"
      _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=74,.parent=37,.alignment=2,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=71,.parent=38,.alignment=3"
      _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=72,.parent=39,.alignment=3"
      _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=73,.parent=41"
      _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=102,.parent=37"
      _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=99,.parent=38"
      _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=100,.parent=39"
      _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=101,.parent=41"
      _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=106,.parent=37"
      _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=103,.parent=38"
      _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=104,.parent=39"
      _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=105,.parent=41"
      _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=86,.parent=37,.alignment=0,.wraptext=-1,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=83,.parent=38,.alignment=3"
      _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=84,.parent=39,.alignment=3"
      _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=85,.parent=41"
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
      _StyleDefs(79)  =   "Named:id=109:RecordSelector"
      _StyleDefs(80)  =   ":id=109,.parent=30"
      _StyleDefs(81)  =   "Named:id=112:FilterBar"
      _StyleDefs(82)  =   ":id=112,.parent=29"
   End
End
Attribute VB_Name = "frmWLOps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const FORM_MIN_WIDTH = 12510 '10995
Private Const FORM_MIN_HEIGHT = 8205

Public Retval As Integer
Public lLogCode As String, lEventCode As String
Public rs_WLEvents As ADODB.Recordset

Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
'Public db As DAO.Database
Private rs_WLOps As ADODB.Recordset
Private DataChanged As Boolean

Dim lRunSequence As String, lCurrentLoggingSuite As String


Private Sub HandleEmptyGrid()
    
   On Error GoTo err_handler
   
   If (rs_WLOps.RecordCount = 0) And (frmWLOps.Visible) Then
      If bWriteOK And modMain.blnWriteMorningReport Then
         'We'll prompt the user
         If (MsgBox("There are no Logging events. Add Logging event?", vbYesNo, "No Logging Events") = vbYes) Then
            btnAdd.SetFocus
            SendKeys "~"
         Else
            'Unload Me
            btnOK.SetFocus
            SendKeys "~"
         End If
      Else
         MsgBox "There are no logging events.", vbOKOnly
         btnOK_Click
      End If
   End If
   
exit_sub:
   Exit Sub
   
exit_function:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub

End Sub


Private Sub btnAdd_Click()
'Dim lRunSequence As String
Dim dLastDAte As Date
Dim dLastTime As Date
Dim sCap As String

   On Error GoTo err_handler
   
   Load frmWLOpsAE
    
   If rs_WLOps.RecordCount > 0 Then
      rs_WLOps.MoveLast
      dLastDAte = Format(rs_WLOps.Fields("Event_Date_To").value, "dd-Mmm-yyyy")
      dLastTime = Format(rs_WLOps.Fields("Event_Time_To").value, "HH:nn:ss")
      frmWLOpsAE.dtpEventDateTimeFrom.value = dLastDAte + dLastTime
      frmWLOpsAE.dtpEventDateTimeTo.value = dLastDAte + dLastTime
   Else
      frmWLOpsAE.dtpEventDateTimeFrom.value = Format(Now(), "dd/mmm/yyyy hh:nn") 'Now()
      frmWLOpsAE.dtpEventDateTimeTo.value = Format(Now(), "dd/mmm/yyyy hh:nn") 'Now()
   End If
    
   frmWLOpsAE.InitialiseAdd
   'Send the caption info
   Set fld = rs_WLOps.Fields("Elapsed_Time")
   sCap = frmWLOpsAE.lblElapsedTime.Caption
   'frmWLOpsAE.lblElapsedTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
   & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
   frmWLOpsAE.lblElapsedTime.Caption = "(" & Replace(sCap, "(x", cu.Label(stbl, fld.Name))
    
   frmWLOpsAE.Show vbModal
    
   If frmWLOpsAE.Retval = ok Then
      'lRunSequence = frmLoggingRuns.lRunSeq
      'lCurrentLoggingSuite = frmLoggingSuite.lSuite
      
      ' The return values have been validated, add the wellid and
      ' Plug sequence and update the database
      rs_WLOps.AddNew
      rs_WLOps.Fields("WOAuto").value = CreateGUID
      rs_WLOps.Fields("WRAuto").value = lRunSequence
      ReceiveWLOpsInfo
      rs_WLOps.Update
      rs_WLOps.Sort = "Event_Date_Time_From, Event_Time_From"
      
      DataChanged = True
      DoBatchUpdate
      MaxRow = rs_WLOps.RecordCount
      dbgWLOps.ReBind
      'rs_WLOps.Bookmark = rs_WLOps.LastModified
      rs_WLOps.MoveLast
      dbgWLOps.Bookmark = MakeBookmark(rs_WLOps.AbsolutePosition)
   End If
      
   btnDelete.Enabled = bWriteOK And modMain.blnWriteMorningReport And MaxRow > 0
   Unload frmWLOpsAE
      
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAdd_Click"
   Resume exit_sub
   Resume
End Sub


Private Sub btnDelete_Click()
'This procedure deletes all the operations and mud records associated with this run
' It also deletes the run itself.

Dim bm_next As Variant
Dim rpos As Long
  
On Error GoTo err_handler

  rpos = IndexFromBookmark(dbgWLOps.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then
      If (MsgBox("Delete Operation?", vbYesNo + vbExclamation, "Delete Logging Event") = vbYes) Then
         If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, _
         "Delete Logging Event") = vbYes) Then
            rs_WLOps.AbsolutePosition = rpos
            Screen.MousePointer = vbHourglass
            ShowStatus ("Deleting logging event record...")
            
            rs_WLOps.Delete
            DataChanged = True
            DoBatchUpdate
            MaxRow = rs_WLOps.RecordCount
            btnDelete.Enabled = bWriteOK And modMain.blnWriteMorningReport And MaxRow > 0
            dbgWLOps.ReBind
            Screen.MousePointer = vbDefault
            ShowStatus ("")
            If rs_WLOps.RecordCount > 0 Then
               If MaxRow < rpos Then
                  rs_WLOps.MoveLast
                  dbgWLOps.Bookmark = MakeBookmark(rs_WLOps.AbsolutePosition)
               Else
                  dbgWLOps.ApproxCount = MaxRow
               End If
            Else
               HandleEmptyGrid
            End If
         End If
      End If
   End If
       
exit_sub:
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub

End Sub


Private Sub btnEdit_Click()
    Dim rpos As Long
    Dim bm As Variant
    
    On Error GoTo err_handler

    rpos = IndexFromBookmark(dbgWLOps.GetBookmark(0), 0)
    If rpos >= abs_Start Then
        rs_WLOps.AbsolutePosition = rpos
        Load frmWLOpsAE
        SendWLOpsInfo
        frmWLOpsAE.InitialiseEdit
        frmWLOpsAE.Show vbModal
        If frmWLOpsAE.Retval = ok Then
        '   The return values have been validated, update the database
        '   rs_WLOps.Edit
            ReceiveWLOpsInfo
            If DataChanged Then
               rs_WLOps.Update
               DoBatchUpdate
               rs_WLOps.Sort = "Event_Date_Time_From, Event_Time_From"
               DataChanged = True
               bm = rs_WLOps.Bookmark
               dbgWLOps.ReBind
          '    rs_WLOps.Bookmark = rs_WLOps.LastModified
               rs_WLOps.Bookmark = bm
               dbgWLOps.Bookmark = MakeBookmark(rs_WLOps.AbsolutePosition)
           End If
        End If
        
        Unload frmWLOpsAE
        
    End If

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnEdit_Click"
  Resume exit_sub

End Sub


Private Sub btnOK_Click()

   On Error GoTo err_handler
   
   DoBatchUpdate
   
   Retval = Cancel
   Unload Me
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
   Resume Next 'exit_sub

End Sub


Private Sub DoBatchUpdate()

   On Error GoTo err_handler
    
   If DataChanged Then
      RWEB_Open
      Set rs_WLOps.ActiveConnection = cnRweb
      rs_WLOps.UpdateBatch
      Set rs_WLOps.ActiveConnection = Nothing
      RWEB_Close
      DataChanged = False
   End If
  
exit_sub:
   RWEB_Close
   Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".doBatchUpdate"
  Resume exit_sub
  
End Sub



Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Logging_Ops_Diary"
   Call ConvertGridToExcel(Me, dbgWLOps, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdLessons_Click()
Dim frm As frmLessonsLearned
Dim rs As ADODB.Recordset

   On Error GoTo err_handler
  
   Screen.MousePointer = vbHourglass
   ShowStatus ("Loading Lessons Learned...")

   Set frm = New frmLessonsLearned

   frm.Well = Current.Well.ID
   frm.Hole = Current.Well.HoleID
   
   frm.SourceKeyId = lRunSequence 'rs_LoggingRuns.Fields("WRAuto").Value
   frm.SourceTableName = "Wireline_Run_Table"
   
   frm.SourceTitle = "Logging Run"
   'frm.SourceItem = rs_LoggingRuns.Fields("Run_Number").Value
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.open "SELECT Run_Number FROM Wireline_Run_Table WHERE WRAuto=" & SqlChar(lRunSequence), cnRweb, adOpenForwardOnly, adLockReadOnly
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("Run_Number").value) Then
            frm.SourceItem = rs.Fields("Run_Number").value
         End If
      End If
   End If
   RWEB_Close
   
   frm.Show vbModal, Me
        
exit_sub:
   ReleaseObject rs
   RWEB_Close
   ReleaseObject frm
    
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdLessons_Click"
   Resume exit_sub

End Sub


Private Sub dbgWLOps_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long

   On Error GoTo err_handler

   rpos = IndexFromBookmark(dbgWLOps.GetBookmark(0), 0)

   If rpos >= abs_Start Then
      rs_WLOps.AbsolutePosition = rpos
   End If

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgWLOps_RowColChange"
   Resume exit_sub
End Sub


Private Sub dbgWLOps_SelChange(Cancel As Integer)
Dim rpos As Long
  
   On Error GoTo err_handler
   
   rpos = IndexFromBookmark(dbgWLOps.GetBookmark(0), 0)
    
   If rpos >= abs_Start Then
      rs_WLOps.AbsolutePosition = rpos
   End If

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgWLOps_SelChange"
   Resume exit_sub
End Sub

Private Sub dbgWLOps_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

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
   If NewPosition >= 0 Then
      ApproximatePosition = NewPosition
   End If
   dbgWLOps.ApproxCount = MaxRow

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgWLOps_UnboundReadDataEx"
   Resume exit_sub

End Sub


Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub ReceiveWLOpsInfo()
    
    On Error GoTo err_handler
    
    ' Receive the current Wireline Ops information from the Add/Edit screen
    DataChanged = False
    
   If frmWLOpsAE.dtpEventDateTimeFrom.DataChanged Then
      rs_WLOps.Fields("Event_Date_Time_From").value = Format(frmWLOpsAE.dtpEventDateTimeFrom.value, "dd-Mmm-yyyy")
      rs_WLOps.Fields("Event_Time_From").value = Format(frmWLOpsAE.dtpEventDateTimeFrom.value, "HH:nn:ss")
      DataChanged = True
   End If
    
   If frmWLOpsAE.dtpEventDateTimeTo.DataChanged Then
      rs_WLOps.Fields("Event_Date_To").value = Format(frmWLOpsAE.dtpEventDateTimeTo.value, "dd-Mmm-yyyy")
      rs_WLOps.Fields("Event_Time_To").value = Format(frmWLOpsAE.dtpEventDateTimeTo.value, "HH:nn:ss")
      DataChanged = True
   End If
    
   If frmWLOpsAE.dtpEventDateTimeFrom.DataChanged Or frmWLOpsAE.dtpEventDateTimeTo.DataChanged Then
      Set fld = rs_WLOps.Fields("Elapsed_Time")
      rs_WLOps.Fields("Elapsed_Time").value = cu.storeY(stbl, fld.Name, val(frmWLOpsAE.txtElapsedTime.Text))
      DataChanged = True
   End If
    
   If frmWLOpsAE.txtEventDescription.DataChanged Then
      rs_WLOps.Fields("Event_Description").value = frmWLOpsAE.txtEventDescription.Text
      DataChanged = True
   End If
    
 '  rs_WLOps!Log_Code = frmWLOpsAE.rs_LogCodes!Log_Code
 '  rs_WLOps!Log_Code = frmWLOpsAE.dbcLogCodes.Column(0)
 '  rs_WLOps!Log_Description = frmWLOpsAE.rs_LogCodes!Log_Description
 '  rs_WLOps!Event_Code = frmWLOpsAE.rs_EventCodes![WEAuto]
    
    'rs_WLOps!WEAuto = frmWLOpsAE.dbcEventCodes.Column(0)
    
   If Not IsNull(frmWLOpsAE.dbEventCodes.Columns(0).value) And Not IsNull(rs_WLOps.Fields("WEAuto").value) Then
      If rs_WLOps.Fields("WEAuto").value <> frmWLOpsAE.dbEventCodes.Columns(0).value Then
         rs_WLOps.Fields("WEAuto").value = frmWLOpsAE.dbEventCodes.Columns(0).value
         DataChanged = True
      End If
   Else
      rs_WLOps.Fields("WEAuto").value = frmWLOpsAE.dbEventCodes.Columns(0).value
      DataChanged = True
   End If
    
   
 '  rs_WLOps![Event_Code Description] = frmWLOpsAE.rs_EventCodes!Event_Description
    'rs_WLOps!Lost_Time = frmWLOpsAE.chkLostTime.Value
    'rs_WLOps!Down_Time = frmWLOpsAE.chkDownTime.Value
    'rs_WLOps![Bookmark] = frmWLOpsAE.chkBookmark.Value
    
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ReceiveWLOpsInfo"
   Resume Next 'exit_sub
  
End Sub


Private Sub SendWLOpsInfo()
Dim i As Long
Dim sCap As String

    On Error GoTo err_handler
    
   'Send Data to form
   'Send the caption info
    Set fld = rs_WLOps.Fields("Elapsed_Time")
    sCap = frmWLOpsAE.lblElapsedTime.Caption
    frmWLOpsAE.lblElapsedTime.Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
      & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

      
      
   'setup combos
    rs_WLEvents.Filter = "[WEAuto]=" & SqlChar(rs_WLOps!WEAuto)
    If rs_WLEvents.RecordCount > 0 Then
      lLogCode = rs_WLEvents.Fields("LCAuto").value
      frmWLOpsAE.dbLogCodes.Columns(0).value = lLogCode
      'With frmWLOpsAE.dbcLogCodes
      '  For i = 0 To .ListCount - 1
      '    If .Column(0, i) = lLogCode Then
      '      .ListIndex = i
      '    Exit For
      '  End If
      '  Next
      'End With
    End If
    
    Call frmWLOpsAE.LoadEventCodes(lLogCode)
    
    lEventCode = rs_WLOps.Fields("WEAuto").value
    frmWLOpsAE.dbEventCodes.Columns(0).value = lEventCode
    'With frmWLOpsAE.dbcEventCodes
    'For i = 0 To .ListCount - 1
    '  If .Column(0, i) = lEventCode Then
    '    .ListIndex = i
    '    Exit For
    '  End If
    'Next
    'End With
    
    
    If IsNull(rs_WLOps.Fields("Event_Date_Time_From").value) Or IsNull(rs_WLOps.Fields("Event_Time_From").value) Then
      frmWLOpsAE.dtpEventDateTimeFrom = Empty
    Else
      frmWLOpsAE.dtpEventDateTimeFrom = rs_WLOps.Fields("Event_Date_Time_From").value _
      + rs_WLOps.Fields("Event_Time_From").value
    End If
    If IsNull(rs_WLOps.Fields("Event_Date_To").value) Or IsNull(rs_WLOps.Fields("Event_Time_To").value) Then
      frmWLOpsAE.dtpEventDateTimeTo = Empty
    Else
      frmWLOpsAE.dtpEventDateTimeTo = rs_WLOps!Event_Date_To _
      + rs_WLOps.Fields("Event_Time_To").value
    End If
    Set fld = rs_WLOps.Fields("Elapsed_Time")
    frmWLOpsAE.txtElapsedTime.Text = IIf(IsNull(rs_WLOps.Fields("Elapsed_Time").value), "", cu.getX(stbl, fld.Name, fld.value))
    frmWLOpsAE.txtEventDescription.Text = IIf(IsNull(rs_WLOps.Fields("Event_Description").value), "", rs_WLOps.Fields("Event_Description").value)
   'frmWLOpsAE.chkLostTime.Value = rs_WLOps!Lost_Time
   'frmWLOpsAE.chkDownTime.Value = rs_WLOps!Down_Time
   'frmWLOpsAE.chkBookmark.Value = rs_WLOps![Bookmark]
 '  frmWLOpsAE.rs_LogCodes.FindFirst "Log_Code = " & iLogCode
 '  frmWLOpsAE.UpdateEvents iLogCode
 '  frmWLOpsAE.rs_EventCodes.FindFirst "[WEAuto] = " & iEventCode
 
 '  assign log and Event_Code combos
   
  '  frmWLOpsAE.rs_EventCodes.Filter = "Log_Code = " & frmWLOpsAE.dbcLogCodes
  '  frmWLOpsAE.dbcEventCodes.Clear
  '  frmWLOpsAE.dbcEventCodes.Column() = frmWLOpsAE.rs_EventCodes.GetRows                                    'frmWLOpsAE.rs_LogCodes!Log_Description
   'frmWLOpsAE.rs_EventCodes!Event_Description
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SendWLOpsInfo"
  Resume Next 'exit_sub
  
End Sub
Private Sub SetGridColumns()
  
  Dim rs As ADODB.Recordset
  Dim sSql As String
  Dim cItem As TrueDBGrid80.ValueItem
  Dim sCap As String
  
  On Error GoTo err_handler
  
  sSql = "SELECT LCAuto, Log_Description " _
    & "From Wireline_Log_Codes"
  Set rs = New ADODB.Recordset
  rs.CursorLocation = adUseClient
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  RWEB_Close
  
  dbgWLOps.Columns(4).ValueItems.Clear
  dbgWLOps.Columns(4).ValueItems.Translate = True
  dbgWLOps.Columns(5).ValueItems.Clear
  dbgWLOps.Columns(5).ValueItems.Translate = True
  
  
  
  Set cItem = New TrueDBGrid80.ValueItem
  
  Do While Not rs.EOF
    cItem.DisplayValue = rs.Fields("Log_Description").value
    cItem.value = rs.Fields("LCAuto").value
    dbgWLOps.Columns(4).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  rs.Close
  
  sSql = "SELECT WEAuto, Event_Description FROM Wireline_Event_Codes "
  RWEB_Open
  rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs.ActiveConnection = Nothing
  RWEB_Close
    
  Do While Not rs.EOF
    cItem.DisplayValue = rs.Fields("Event_Description").value
    cItem.value = rs.Fields("WEAuto").value
    dbgWLOps.Columns(5).ValueItems.Add cItem
    rs.MoveNext
  Loop
  
  rs.Close
  Set rs = Nothing
        
exit_sub:
  RWEB_Close
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".SetGridColumns"
  Resume exit_sub
 
End Sub


Private Sub Form_Load()
Dim sSql As String
Dim sCap As String
    
    On Error GoTo err_handler
    
   FontFormControls Me
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
    
    
'   lRunSequence = frmLoggingRuns.rs_LoggingRuns![WRAuto]
'   lCurrentLoggingSuite = frmLoggingSuite.rs_Logging![WHAuto]
   If IsFormLoaded("frmWLPressureData") Then
      lRunSequence = frmWLPressureData.sRunSeq
      lCurrentLoggingSuite = frmWLPressureData.sLogSeq
   ElseIf IsFormLoaded("frmSWC") Then
      lRunSequence = frmSWC.sRunSeq
      lCurrentLoggingSuite = frmSWC.sLogSeq
   ElseIf IsFormLoaded("frmRSWC") Then
      lRunSequence = frmRSWC.sRunSeq
      lCurrentLoggingSuite = frmRSWC.sLogSeq
   Else
      lRunSequence = frmLoggingRuns.lRunSeq
      lCurrentLoggingSuite = frmLoggingSuite.lSuite
   End If
    
    DataChanged = False
    Set cu = New UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
'    Set cu = frmWLOps
    stbl = "Wireline_Ops_Table"
'   set grid columns to translate log and event codes
    SetGridColumns

'   create event recordset to populate edit form combo box
    sSql = "SELECT WEAuto, LCAuto, Event_Description " _
      & " FROM Wireline_Event_Codes ORDER BY Seq"
      
    Set rs_WLEvents = New ADODB.Recordset
    rs_WLEvents.CursorLocation = adUseClient
    RWEB_Open
    rs_WLEvents.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_WLEvents.ActiveConnection = Nothing
    RWEB_Close
       
    sSql = "SELECT WOAuto, WRAuto, WEAuto, Event_Date_Time_From, " _
      & "Event_Time_From, Event_Date_To, Event_Time_To, Elapsed_Time, " _
      & "Event_Description FROM Wireline_Ops_Table " _
      & " WHERE WRAuto = " & SqlChar(lRunSequence) _
      & " ORDER BY Event_Date_Time_From, Event_Time_From"
    
    Set rs_WLOps = New ADODB.Recordset
    rs_WLOps.CursorLocation = adUseClient
    RWEB_Open
    rs_WLOps.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_WLOps.Properties("Update Criteria") = adCriteriaKey
    Set rs_WLOps.ActiveConnection = Nothing
    RWEB_Close
    
    MaxRow = rs_WLOps.RecordCount
    MaxCol = 7
    dbgWLOps.ReBind
    If MaxRow > 0 Then
      rs_WLOps.MoveLast
      dbgWLOps.Bookmark = MakeBookmark(rs_WLOps.AbsolutePosition)
    End If
    'Setup Grid headings
    Set fld = rs_WLOps!Elapsed_Time
    sCap = dbgWLOps.Columns(3).Caption
    dbgWLOps.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

    btnAdd.Enabled = bWriteOK And modMain.blnWriteMorningReport
    btnDelete.Enabled = bWriteOK And modMain.blnWriteMorningReport
    
    btnEdit.Enabled = modMain.blnReadMorningReport
   If (Not bWriteOK) Or (Not modMain.blnWriteMorningReport) Then
      btnEdit.Caption = "&View..."
   End If
    
    'xCentre Me
    
   btnAdd.Left = (Screen.TwipsPerPixelX * 6)
   btnEdit.Left = btnAdd.Left + btnAdd.Width + (Screen.TwipsPerPixelX * 8)
   btnDelete.Left = btnEdit.Left + btnEdit.Width + (Screen.TwipsPerPixelX * 8)
   
    ' ## Check module security
    dbgWLOps.Visible = modMain.blnReadMorningReport
    
    cmdLessons.Enabled = modMain.blnReadLessons
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long
Dim savebm As Variant
Dim X As Variant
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
        savebm = rs_WLOps.Bookmark
        On Error GoTo err_handler
        
        rs_WLOps.AbsolutePosition = index
        
        Select Case Col
            Case 0
              GetUserData = Format(rs_WLOps.Fields("Event_Date_Time_From").value, "dd-Mmm-yyyy")
            Case 1
              GetUserData = rs_WLOps.Fields("Event_Time_From").value
            Case 2
              GetUserData = rs_WLOps.Fields("Event_Time_To").value
            Case 3
              Set fld = rs_WLOps.Fields("Elapsed_Time")
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
              'GetUserData = rs_WLOps!Elapsed_Time
            Case 4
               If Not IsNull(rs_WLOps.Fields("WEAuto").value) Then
                  rs_WLEvents.Filter = "[WEAuto]=" & SqlChar(rs_WLOps.Fields("WEAuto").value)
                  If rs_WLEvents.RecordCount > 0 Then
                    GetUserData = rs_WLEvents.Fields("LCAuto").value
                  Else
                    GetUserData = Null
                  End If
               Else
                 GetUserData = Null
               End If
            Case 5
              GetUserData = rs_WLOps.Fields("WEAuto").value
            Case 6
              GetUserData = rs_WLOps.Fields("Event_Description").value
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_WLOps.Bookmark = savebm
        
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
Resume
End Function


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
   If (UnloadMode = vbFormControlMenu) Or (UnloadMode = vbFormCode) Then '(0 or 1)
      On Error GoTo err_handler
      
      DoBatchUpdate
      
      Retval = Cancel
   End If

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
   Resume Next 'exit_sub
Resume
End Sub

Private Sub Form_Resize()
   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then '7455 Then
         Me.Height = FORM_MIN_HEIGHT '7455
      End If
   End If
   
   btnOK.Left = Me.ScaleWidth - btnOK.Width - (Screen.TwipsPerPixelX * 6)
   btnOK.Top = Me.ScaleHeight - btnOK.Height - (Screen.TwipsPerPixelY * 6)
   
   dbgWLOps.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 6) * 2
   dbgWLOps.Height = btnOK.Top - (Screen.TwipsPerPixelY * 6) * 2

   btnAdd.Top = btnOK.Top
   btnEdit.Top = btnOK.Top
   btnDelete.Top = btnOK.Top
   cmdLessons.Top = btnOK.Top
   cmdExportToExcel.Top = btnOK.Top
   cmdLessons.Left = btnDelete.Left + btnDelete.Width + (btnOK.Left - (btnDelete.Left + btnDelete.Width)) / 2 ' + (Screen.TwipsPerPixelX * 8) * 2
   'cmdExportToExcel.Left = btnDelete.Left + btnDelete.Width + (btnOK.Left - (btnDelete.Left + btnDelete.Width)) / 2
   cmdExportToExcel.Left = cmdLessons.Left - cmdExportToExcel.Width - (Screen.TwipsPerPixelX * 8)
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
   
   rs_WLEvents.Close
   Set rs_WLEvents = Nothing
   rs_WLOps.Close
   Set rs_WLOps = Nothing

   Unhook

End Sub

