VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWLPressureHeader 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pressure Survey Header Form"
   ClientHeight    =   5835
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13905
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   72
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   5835
   ScaleWidth      =   13905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Select Logging Suite/Run"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5595
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   11865
      Begin TrueDBGrid80.TDBGrid dbgLoggingSuites 
         Height          =   5205
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   11595
         _ExtentX        =   20452
         _ExtentY        =   9181
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Date"
         Columns(0).DataField=   "Date"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Suite"
         Columns(1).DataField=   "Suite"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Run"
         Columns(2).DataField=   "Engineers"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Tool String"
         Columns(3).DataField=   "Witnesses"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Depth From (x)"
         Columns(4).DataField=   "Max BHT Temp"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Depth To (x)"
         Columns(5).DataField=   "Max Deviation"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Pretests"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Source"
         Columns(7).DataField=   "Type"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   8
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=8"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2223"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2143"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1402"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1323"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1349"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1270"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=1"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=7911"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=7832"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=0"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=2858"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2778"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8193"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=6"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1958"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1879"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8193"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=7"
         Splits(0)._ColumnProps(37)=   "Column(6).Width=1402"
         Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=1323"
         Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=1"
         Splits(0)._ColumnProps(42)=   "Column(6).Order=5"
         Splits(0)._ColumnProps(43)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(7).Order=8"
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
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(20)  =   "RecordSelectorStyle:id=135,.parent=2,.namedParent=137"
         _StyleDefs(21)  =   "FilterBarStyle:id=138,.parent=1,.namedParent=140"
         _StyleDefs(22)  =   "Splits(0).Style:id=37,.parent=1"
         _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=46,.parent=4"
         _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=38,.parent=2"
         _StyleDefs(25)  =   "Splits(0).FooterStyle:id=39,.parent=3"
         _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=40,.parent=5"
         _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=42,.parent=6"
         _StyleDefs(28)  =   "Splits(0).EditorStyle:id=41,.parent=7"
         _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=43,.parent=8"
         _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=44,.parent=9"
         _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=45,.parent=10"
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=136,.parent=135"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=139,.parent=138"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=74,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=71,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=72,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=73,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=78,.parent=37,.alignment=0,.locked=0"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=41"
         _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=102,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=99,.parent=38,.alignment=3"
         _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=100,.parent=39,.alignment=3"
         _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=101,.parent=41"
         _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=106,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=103,.parent=38,.alignment=3"
         _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=104,.parent=39,.alignment=3"
         _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=105,.parent=41"
         _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=134,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=131,.parent=38,.alignment=3"
         _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=132,.parent=39,.alignment=3"
         _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=133,.parent=41"
         _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=14,.parent=37"
         _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=11,.parent=38"
         _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=12,.parent=39"
         _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=13,.parent=41"
         _StyleDefs(66)  =   "Named:id=29:Normal"
         _StyleDefs(67)  =   ":id=29,.parent=0"
         _StyleDefs(68)  =   "Named:id=30:Heading"
         _StyleDefs(69)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(70)  =   ":id=30,.wraptext=-1"
         _StyleDefs(71)  =   "Named:id=31:Footing"
         _StyleDefs(72)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(73)  =   "Named:id=32:Selected"
         _StyleDefs(74)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(75)  =   "Named:id=33:Caption"
         _StyleDefs(76)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(77)  =   "Named:id=34:HighlightRow"
         _StyleDefs(78)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(79)  =   "Named:id=35:EvenRow"
         _StyleDefs(80)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(81)  =   "Named:id=36:OddRow"
         _StyleDefs(82)  =   ":id=36,.parent=29"
         _StyleDefs(83)  =   "Named:id=137:RecordSelector"
         _StyleDefs(84)  =   ":id=137,.parent=30"
         _StyleDefs(85)  =   "Named:id=140:FilterBar"
         _StyleDefs(86)  =   ":id=140,.parent=29"
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Print/Preview"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   12105
      TabIndex        =   3
      Top             =   2145
      Width           =   1695
      Begin VB.CommandButton btnReports 
         Caption         =   "&Reports..."
         Height          =   375
         Left            =   240
         TabIndex        =   4
         ToolTipText     =   "Generate Pressure Data Reports"
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   12360
      TabIndex        =   2
      Top             =   5340
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Tools/Pressures"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1860
      Left            =   12120
      TabIndex        =   0
      Top             =   120
      Width           =   1695
      Begin VB.CommandButton cmdExportToExcel 
         Height          =   375
         Left            =   645
         MaskColor       =   &H00FF00FF&
         Picture         =   "WLPressureHeader.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1290
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton btnPressures 
         Caption         =   "&Pressures..."
         Height          =   375
         Left            =   240
         TabIndex        =   5
         ToolTipText     =   "Open the Pressure Data Grid"
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton btnToolData 
         Caption         =   "&Tool Data..."
         Height          =   375
         Left            =   240
         TabIndex        =   1
         ToolTipText     =   "Enter Tool Info"
         Top             =   360
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmWLPressureHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rs_LoggingSuite As ADODB.Recordset
Public lCurrentLoggingSuite As String
Public lCurrentLoggingRun As String
Public lCurrentType As String
Public SuiteNo As Variant
Public RunNo As Variant
Public dCurrentRunDate As Variant
Public dDateMudCheck As Variant
Public sCurrentToolString As Variant

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.Field

Dim fNames() As Variant
Dim fCols() As Variant
Dim fmt() As Variant

Dim savemaxrow As Long
Dim savemaxcol As Integer


Private Function GetMudCheckDate() As Variant
Dim rs As ADODB.Recordset
Dim sSql As String
  
   sSql = "SELECT Wireline_Mud_Table.Date_Mud_Check " _
      & " FROM (Wireline_Mud_Table INNER JOIN Wireline_Run_Table " _
      & " ON Wireline_Mud_Table.WMAuto = Wireline_Run_Table.WMAuto) " _
      & " WHERE  (Wireline_Run_Table.WRAuto = " & SqlGUID(lCurrentLoggingRun) & ")"
    
  
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
  
   GetMudCheckDate = Null
   If Not rs.EOF Then GetMudCheckDate = rs.Fields("Date_Mud_Check").value
  
   rs.Close
   Set rs = Nothing
End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim index As Long, savebm As Variant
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
        savebm = rs_LoggingSuite.Bookmark
        On Error GoTo err_handler
        
        rs_LoggingSuite.AbsolutePosition = index
        
        Select Case Col
            Case 0
              'GetUserData = IIf(rs_LoggingSuite.fields("Type").value = "WIRELINEP", "WIRELINE", "LWD")
              GetUserData = rs_LoggingSuite.Fields("Dates").value
            Case 1
              'GetUserData = rs_LoggingSuite.fields("Dates").value
              GetUserData = rs_LoggingSuite.Fields("Suite").value
            Case 2
              'GetUserData = rs_LoggingSuite.fields("Suite").value
              GetUserData = rs_LoggingSuite.Fields("Run_Number").value
            Case 3
              'GetUserData = rs_LoggingSuite.fields("Run_Number").value
              GetUserData = rs_LoggingSuite.Fields("Tool_String").value
              
'            Case 4
'               GetUserData = rs_LoggingSuite.fields("Tool_String").value
            
            Case 4, 5
            ' UOM conversion
              Set fld = rs_LoggingSuite.Fields(Getfld(Col))
              X = cu.getX(stbl, fld.Name, fld.value)
              GetUserData = Format(X, Getfmt(Col))

            Case 6   '# Pretests
               GetUserData = GetNumberPretests(rs_LoggingSuite.Fields("WRAuto").value)
               If GetUserData = 0 Then
                  GetUserData = ""
               End If
               
            Case 7
               GetUserData = IIf(rs_LoggingSuite.Fields("Type").value = SWIRELINE, "WIRELINE", "LWD")
               
            Case Else
              'this should not have happened!
        End Select
    End If
    
    On Error Resume Next
    rs_LoggingSuite.Bookmark = savebm
    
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


Private Function GetNumberPretests(ByVal sRunID As String) As Long
Dim oTmpRS As ADODB.Recordset
Dim sSql As String

   On Error GoTo err_handler
   sSql = "SELECT COUNT(*)"
   sSql = sSql & " FROM Wireline_Pressure_Data_Table"
   sSql = sSql & " WHERE WRAuto=" & SqlChar(sRunID)
   Set oTmpRS = New ADODB.Recordset
   RWEB_Open
   oTmpRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If oTmpRS.State <> adStateClosed Then
      If Not oTmpRS.EOF Then
         If Not IsNull(oTmpRS.Fields(0).value) Then
            GetNumberPretests = oTmpRS.Fields(0).value
         End If
      End If
   End If
   
exit_function:
   ReleaseObject oTmpRS
   RWEB_Close
   Exit Function
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetNumberPretests"
   Resume exit_function
End Function


Private Function Getfld(icol As Integer) As String
  
  Dim i As Integer
   
  Getfld = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfld = fNames(i)
      Exit Function
    End If
  Next
  
   
End Function

Private Function Getfmt(icol As Integer) As String
  Dim i As Integer
   
  Getfmt = ""
  For i = LBound(fCols) To UBound(fCols)
    If fCols(i) = icol Then
      Getfmt = fmt(i)
      Exit Function
    End If
  Next
  
End Function


Private Sub btnClose_Click()
  
    Unload Me

End Sub

Private Sub btnPressures_Click()

   On Error GoTo err_handler

   Screen.MousePointer = vbHourglass
   
   ShowStatus ("Loading Wireline Pressure Data form...")
   
   lCurrentLoggingSuite = rs_LoggingSuite.Fields("WHAuto").value
   lCurrentLoggingRun = rs_LoggingSuite.Fields("WRAuto").value
   lCurrentType = rs_LoggingSuite.Fields("Type").value
   dDateMudCheck = GetMudCheckDate
   sCurrentToolString = rs_LoggingSuite.Fields("Tool_String").value
   SuiteNo = rs_LoggingSuite.Fields("Suite").value
   RunNo = rs_LoggingSuite.Fields("Run_Number").value
   
   savemaxrow = MaxRow
   savemaxcol = MaxCol
   
   Load frmWLPressureData
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
   Me.Enabled = False
   frmWLPressureData.Show vbModeless, Me  'vbModal
   
   'MaxRow = savemaxrow
   'MaxCol = savemaxcol
    
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPressures_Click"
   Resume exit_sub
      
End Sub

Private Sub btnReports_Click()

  If rs_LoggingSuite.RecordCount > 0 Then
    Screen.MousePointer = vbHourglass
    lCurrentLoggingSuite = rs_LoggingSuite![WHAuto]
    lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
    ShowStatus ("Loading Report Options Form...")
    Load frmWLPressureReports
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    frmWLPressureReports.Show vbModal
  End If
  
End Sub

Private Sub btnToolData_Click()

  Screen.MousePointer = vbHourglass
  ShowStatus ("Loading Tool Header form...")
  
  lCurrentLoggingSuite = rs_LoggingSuite![WHAuto]
  lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
  lCurrentType = rs_LoggingSuite![Type]
  If lCurrentType = SWIRELINE Then
      dCurrentRunDate = rs_LoggingSuite!Run_Date
  ElseIf lCurrentType = SLWD Then
      dCurrentRunDate = rs_LoggingSuite!Dates
  End If
  sCurrentToolString = rs_LoggingSuite!Tool_String
  SuiteNo = rs_LoggingSuite![Suite]
  RunNo = rs_LoggingSuite!Run_Number
  
  Load frmWLPressureDataHeaderAE
  Screen.MousePointer = vbDefault
  ShowStatus ("Ready")
  frmWLPressureDataHeaderAE.Show vbModal

End Sub






Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Pressure_Suite_Run"
   Call ConvertGridToExcel(Me, dbgLoggingSuites, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgLoggingSuites_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  
  Dim rpos As Long
  
  On Error GoTo err_handler
    
  rpos = IndexFromBookmark(dbgLoggingSuites.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then _
      rs_LoggingSuite.AbsolutePosition = rpos



'Dim bk1 As String, bk2 As String, lCurrentLoggingSuite As Long'
'
'bk1 = LastRow
'bk2 = dbgLoggingSuite.Bookmark
'If bk1 <> bk2 Then
'    Screen.MousePointer = vbHourglass
'    lCurrentLoggingSuite = dsLoggingSuite.Recordset.Fields("WHAuto").Value
'    dsLoggingRun.RecordSource = "SELECT Wireline_Run_Table.*" _
'                                & " FROM Wireline_Header_Table INNER JOIN " _
'                                & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = " _
'                                & " Wireline_Run_Table.WHAuto" _
'                                & " Where (((Wireline_Run_Table.[Well Sequence]) = " & WellID & ")" _
'                                & " And ((Wireline_Run_Table.WHAuto) = " & lCurrentLoggingSuite & "))" _
'                                & " ORDER BY Wireline_Run_Table.[Sequence], Wireline_Run_Table.Run_Number"
'    dsLoggingRun.Refresh
'    If dsLoggingRun.Recordset.RecordCount = 0 Then
'        btnPressures.Enabled = False
'    Else
'        btnPressures.Enabled = True
'    End If
'    Screen.MousePointer = vbDefault
'End If

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_RowColChange"
   Resume exit_sub
  
End Sub

Private Sub dbgLoggingSuites_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
            RowBuf.value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
        Next j
    
      ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
      ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
'   Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
'   Set the approximate scroll bar position. Only
'   nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
      dbgLoggingSuites.ApproxCount = MaxRow
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dbgLoggingSuites_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub Form_Activate()
   HandleEmptyGrid
   
   If (savemaxrow <> -1) And (savemaxcol <> -1) Then
      MaxRow = savemaxrow
      MaxCol = savemaxcol
      
      'Refresh the # of Pretest rows
      dbgLoggingSuites.RefetchCol 6
      
      savemaxrow = -1
      savemaxcol = -1
   End If
   
End Sub

Private Sub HandleEmptyGrid()
   Dim sMsg As String
   
   On Error GoTo err_handler
   
   If (rs_LoggingSuite.RecordCount = 0) And _
      (frmWLPressureHeader.Visible) Then
            
       sMsg = "There are no Logging Suites with Runs." & vbCr _
         & vbCr & "General steps to create a logging run:-" _
         & vbCr & "1.  Go to the Logging screen" _
         & vbCr & "2.  Add a logging suite" _
         & vbCr & "3.  Define a mud record for new suite" _
         & vbCr & "4.  Add a logging run."

       If (MsgBox(sMsg, vbOKOnly + vbInformation, "No Logging Suites with Runs") = vbOK) Then
         Unload Me
       End If
   End If

exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".HandleEmptyGrid"
   Resume exit_sub
  
End Sub

Private Sub Form_Load()
Dim sSql As String, Criteria As String
Dim sCap As String
Dim i As Integer
    
   On Error GoTo err_handler
   FontFormControls Me
   
   savemaxrow = -1
   savemaxcol = -1
  
' set units conversion object
  Set cu = New UOM
  cu.connectionString = cnRweb.connectionString
  cu.Load cu.connectionString, Cur_DisplayUnit
  stbl = "Wireline_Run_Table"

' UOM Conversion arrays:-
  fNames = Array("Log_From_Depth", "Log_To_Depth")
  
  fCols = Array(4, 5)                   '..grid column fields
  fmt = Array("0.00", "0.00")           '..format decimals


  
  frmSWCMain.Caption = sAppName & "  -  " & Current.Well.Name
  
'  sSql = "(SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Date, 'WIRELINEP' AS Type  FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON  Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)  WHERE Wireline_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
'         & " Union All " _
'         & " (SELECT A.ServiceDate AS Dates, NULL AS Suite, CONVERT(nvarchar(10),A.RunNo) AS Run_Number, A.ToolString_Desc AS Tool_String, C.Start_Interval AS Log_From_Depth, C.End_Interval AS Log_To_Depth, C.ToolData_ID AS WHAuto, A.LWDHeader_ID AS WRAuto, NULL AS Run_Date, 'LWDP' AS Type FROM LWD_HEADER A INNER JOIN LWD_TOOLS B ON A.LWDHeader_ID = B.LWDHeader_ID AND A.Well_ID = B.Well_ID AND A.Hole_ID = B.Hole_ID INNER JOIN LWD_DATA_ACQUISITION C ON B.Tool_ID = C.Tool_ID AND B.Well_ID = C.Well_ID AND B.Hole_ID = C.Hole_ID WHERE A.Hole_ID = " & SqlChar(Current.Well.HoleID) & ") " _
'         & " ORDER BY [Type] Desc, Dates ASC, Suite ASC, Run_Number ASC "
         
' sSql = "(SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Date, 'WIRELINEP' AS Type  FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON  Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)  WHERE Wireline_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
'         & " Union All " _
'         & " (SELECT A.ServiceDate AS Dates, NULL AS Suite, CONVERT(nvarchar(10),A.RunNo) AS Run_Number, A.ToolString_Desc AS Tool_String, (select Min(Start_Interval) from LWD_DATA_ACQUISITION ZZ where ZZ.Tool_ID = B.Tool_ID) AS Log_From_Depth, (select Max(End_Interval) from LWD_DATA_ACQUISITION YY where YY.Tool_ID = B.Tool_ID) AS Log_To_Depth, B.Tool_ID AS WHAuto, A.LWDHeader_ID AS WRAuto, NULL AS Run_Date, 'LWDP' AS Type FROM LWD_HEADER A INNER JOIN LWD_TOOLS B ON A.LWDHeader_ID = B.LWDHeader_ID AND A.Well_ID = B.Well_ID AND A.Hole_ID = B.Hole_ID WHERE A.Hole_ID = " & SqlChar(Current.Well.HoleID) & ") " _
'         & " ORDER BY [Type] Desc, Dates ASC, Suite ASC, Run_Number ASC "
  
sSql = "(SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Date, 'WIRELINEP' AS Type  FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON  Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)  WHERE Wireline_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
         & " Union All " _
         & " (SELECT Distinct A.ServiceDate AS Dates, NULL AS Suite, CONVERT(nvarchar(10),A.RunNo) AS Run_Number, A.ToolString_Desc AS Tool_String, (select Max(End_Interval) from LWD_DATA_ACQUISITION ZZ Inner Join LWD_TOOLS ZY On ZZ.Tool_ID = ZY.Tool_ID where ZY.LWDHeader_ID = A.LWDHeader_ID) AS Log_From_Depth, (select Min(Start_Interval)  from LWD_DATA_ACQUISITION ZZ Inner Join LWD_TOOLS ZY On ZZ.Tool_ID = ZY.Tool_ID where ZY.LWDHeader_ID = A.LWDHeader_ID) AS Log_To_Depth, A.LWDHeader_ID AS WHAuto, A.LWDHeader_ID AS WRAuto, NULL AS Run_Date, 'LWDP' AS Type FROM LWD_HEADER A INNER JOIN LWD_TOOLS B ON A.LWDHeader_ID = B.LWDHeader_ID AND A.Well_ID = B.Well_ID AND A.Hole_ID = B.Hole_ID WHERE A.Hole_ID = " & SqlChar(Current.Well.HoleID) & ") " _
         & " ORDER BY [Type] Desc, Dates ASC, Suite ASC, Run_Number ASC "
  

'  sSql = "SELECT Wireline_Header_Table.Dates, Wireline_Header_Table.Suite, " _
'    & "Wireline_Run_Table.Run_Number, Wireline_Run_Table.Tool_String, " _
'    & "Wireline_Run_Table.Log_From_Depth , Wireline_Run_Table.Log_To_Depth, " _
'    & "Wireline_Header_Table.WHAuto, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Date " _
'    & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON " _
'    & " Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) " _
'    & " WHERE Wireline_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) _
'    & " ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Seq, Wireline_Run_Table.Run_Number"
'
'  sSql = sSql & "UNION ALL "
'
'  sSql = sSql & "SELECT " _
'            & "A.ServiceDate AS Dates, NULL AS Suite, A.RunNo AS Run_Number, B.ToolDescription AS Tool_String, C.Start_Interval AS Log_From_Depth, C.End_Interval AS Log_To_Depth, A.LWDHeader_ID AS WHAuto, B.Tool_ID AS WRAuto, NULL AS Run_Date " _
'         & "FROM LWD_HEADER A " _
'            & "INNER JOIN LWD_TOOLS B ON A.LWDHeader_ID = B.LWDHeader_ID AND A.Well_ID = B.Well_ID AND A.Hole_ID = B.Hole_ID " _
'            & "INNER JOIN LWD_DATA_ACQUISITION C ON B.Tool_ID = C.Tool_ID AND B.Well_ID = C.Well_ID AND B.Hole_ID = C.Hole_ID " _
'         & "WHERE A.Hole_ID = " & SqlChar(Current.Well.HoleID) _
'         & "ORDER BY A.Suite, A.RunNo"


  Set rs_LoggingSuite = New ADODB.Recordset
  rs_LoggingSuite.CursorLocation = adUseClient
  RWEB_Open
  rs_LoggingSuite.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_LoggingSuite.ActiveConnection = Nothing
  RWEB_Close
  
  
' try and locate a SWC run
  If rs_LoggingSuite.RecordCount > 0 Then
    Criteria = "(Tool_String LIKE '%MDT%') OR (Tool_String LIKE '%RCI%') OR (Tool_String LIKE '%RDT%')"
    rs_LoggingSuite.Filter = Criteria
    If rs_LoggingSuite.RecordCount > 0 Then
      rs_LoggingSuite.MoveLast
      Criteria = "WRAuto=" & SqlChar(rs_LoggingSuite.Fields("WRAuto").value)
      rs_LoggingSuite.Filter = ""
      rs_LoggingSuite.MoveLast
      rs_LoggingSuite.Find Criteria, 0, adSearchBackward
      If rs_LoggingSuite.BOF Then rs_LoggingSuite.MoveFirst
    Else
      rs_LoggingSuite.Filter = ""
    End If
  End If
          
' setup grid
  MaxRow = rs_LoggingSuite.RecordCount
  MaxCol = 8
  dbgLoggingSuites.Columns(7).Merge = dbgMergeFree
  dbgLoggingSuites.Columns(0).Merge = dbgMergeFree
  dbgLoggingSuites.Columns(1).Merge = dbgMergeFree
  
  dbgLoggingSuites.Columns(7).Width = 1000
  dbgLoggingSuites.Columns(3).Width = 3000
  
  dbgLoggingSuites.ReBind
  If MaxRow > 0 Then
    dbgLoggingSuites.Bookmark = MakeBookmark(rs_LoggingSuite.AbsolutePosition)
    lCurrentLoggingSuite = rs_LoggingSuite![WHAuto]
    lCurrentLoggingRun = rs_LoggingSuite![WRAuto]
  End If
  
  btnReports.Enabled = MaxRow > 0
  
  With dbgLoggingSuites.Splits(0)
      .Columns(7).Order = 0
  End With
'
' set units labels on grid-column headings
'
  For i = LBound(fCols) To UBound(fCols)
    Set fld = rs_LoggingSuite.Fields(fNames(i))
    sCap = dbgLoggingSuites.Columns(fCols(i)).Caption
    dbgLoggingSuites.Columns(fCols(i)).Caption = Mid(sCap, 1, InStr(sCap, _
      "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
  Next
  
  'xCentre Me
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub


Private Sub Form_Resize()
   Frame3.Left = Me.ScaleWidth - Frame3.Width - (Screen.TwipsPerPixelX * 6)
   Frame5.Left = Frame3.Left
   Frame1.Width = Frame3.Left - Frame1.Left - (Screen.TwipsPerPixelX * 8)
   dbgLoggingSuites.Width = Frame1.Width - dbgLoggingSuites.Left - (Screen.TwipsPerPixelX * 8)
   
   btnClose.Left = Frame3.Left + btnToolData.Left

End Sub

Private Sub Form_Unload(Cancel As Integer)
  '  On Error Resume Next
'  If Not rs_LoggingSuite Is Nothing Then
'    rs_LoggingSuite.Close
'    Set rs_LoggingSuite = Nothing
'  End If
   ReleaseObject rs_LoggingSuite
   mdiGeois.Enabled = True
   mdiGeois.SetFocus

End Sub
