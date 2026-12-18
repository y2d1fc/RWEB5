VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmImportAdditionalParams 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportAdditionalParams.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   5
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   1050
      TabIndex        =   4
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   2160
      TabIndex        =   3
      Top             =   4290
      Width           =   1125
   End
   Begin VB.PictureBox picInfo 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      ScaleHeight     =   885
      ScaleWidth      =   8490
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Additional Parameters"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   2
         Top             =   180
         Width           =   1860
      End
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Additional parameters required to process the import data file."
         Height          =   195
         Left            =   690
         TabIndex        =   1
         Top             =   420
         Width           =   4290
      End
   End
   Begin TrueOleDBGrid80.TDBGrid dbSurveyType 
      Height          =   315
      Left            =   3930
      TabIndex        =   6
      Top             =   2370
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
      Splits(0).RecordSelectorWidth=   582
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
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
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
      DirectionAfterEnter=   1
      DirectionAfterTab=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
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
      _StyleDefs(18)  =   "RecordSelectorStyle:id=315,.parent=2,.namedParent=317"
      _StyleDefs(19)  =   "FilterBarStyle:id=318,.parent=1,.namedParent=324"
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
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=316,.parent=315"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=323,.parent=318"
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
      _StyleDefs(53)  =   "Named:id=317:RecordSelector"
      _StyleDefs(54)  =   ":id=317,.parent=30"
      _StyleDefs(55)  =   "Named:id=324:FilterBar"
      _StyleDefs(56)  =   ":id=324,.parent=29"
   End
   Begin VB.Label Label7 
      Caption         =   "Survey Type"
      Height          =   255
      Left            =   1980
      TabIndex        =   7
      Top             =   2400
      Width           =   1305
   End
End
Attribute VB_Name = "frmImportAdditionalParams"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions

Private xSurveyType As XArrayDB

Private Sub cmdBack_Click()
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
   If dbSurveyType.Columns(0).Value <> "" Then ''CDbl(txtSurvey(15).Text)
      StdFuncs.SurveyTypeID = dbSurveyType.Columns(0).Value      ''CDbl(txtSurvey(15).Text)
   Else
      MsgBox "Survey Type must be selected", vbInformation ', "Import Survey"
      dbSurveyType.SetFocus
      Exit Sub
   End If
   
   State = wzNext
   Unload Me
End Sub

Private Sub Form_Load()
   Me.AutoRedraw = True
   
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth, picInfo.Top + picInfo.Height + Screen.TwipsPerPixelY), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth - Screen.TwipsPerPixelX, picInfo.Top + picInfo.Height), vb3DShadow
   
   cmdCancel.Top = Me.ScaleHeight - cmdCancel.Height - (Screen.TwipsPerPixelY * 10)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 10)
   
   cmdNext.Left = cmdCancel.Left - cmdNext.Width - (Screen.TwipsPerPixelX * 10)
   cmdNext.Top = cmdCancel.Top
   
   cmdBack.Left = cmdNext.Left - cmdBack.Width
   cmdBack.Top = cmdCancel.Top
  
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 13))-(Me.ScaleWidth, cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 14))-(Me.ScaleWidth - (Screen.TwipsPerPixelX * 1), cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DShadow
   
   State = wzCancel

   LoadSurveyTypeData
   
   Set xSurveyType = New XArrayDB
   xSurveyType.ReDim 0, 0, 0, 0
   xSurveyType(0, 0) = StdFuncs.SurveyTypeID  'IIf(IsNull(rs.Fields("Survey_Type_ID").Value), "", rs.Fields("Survey_Type_ID").Value)
   Set dbSurveyType.Array = xSurveyType
   dbSurveyType.ReBind

End Sub


Private Sub LoadSurveyTypeData()
Dim rs_SurveyTypes As ADODB.Recordset
Dim sSQL As String
Dim cItem As TrueOleDBGrid80.ValueItem
    
   On Error GoTo err_handler
   
   'Set up the header
   InitGridCombo dbSurveyType
   dbSurveyType.Columns(0).ValueItems.Clear
    
   sSQL = "SELECT Survey_Type_ID, Survey_Type_Desc "
   sSQL = sSQL & " FROM LU_Srvy_Types "
   sSQL = sSQL & " ORDER BY Survey_Type_Desc "
   Set rs_SurveyTypes = New ADODB.Recordset
   rs_SurveyTypes.CursorLocation = adUseClient
   RWEB_Open
   rs_SurveyTypes.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs_SurveyTypes.ActiveConnection = Nothing
   RWEB_Close
    
   Set cItem = New TrueOleDBGrid80.ValueItem
   If rs_SurveyTypes.RecordCount > 0 Then
      rs_SurveyTypes.MoveFirst
      While Not rs_SurveyTypes.EOF
         cItem.Value = rs_SurveyTypes.Fields("Survey_Type_ID").Value
         cItem.DisplayValue = rs_SurveyTypes("Survey_Type_Desc").Value
         dbSurveyType.Columns(0).ValueItems.Add cItem
         rs_SurveyTypes.MoveNext
      Wend
   End If

exit_sub:
   ReleaseObject rs_SurveyTypes
   RWEB_Close
   Exit Sub
    
err_handler:
    
   LogError Err.Number, Err.Description, App.EXEName & "\" & Me.Name & ".LoadSurveyTypeData()"
   Resume exit_sub
Resume
End Sub

