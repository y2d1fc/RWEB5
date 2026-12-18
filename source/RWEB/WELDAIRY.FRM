VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWellDiary 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Well Diary"
   ClientHeight    =   7680
   ClientLeft      =   1260
   ClientTop       =   1470
   ClientWidth     =   11820
   ControlBox      =   0   'False
   HelpContextID   =   23
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7680
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   10050
      MaskColor       =   &H00FF00FF&
      Picture         =   "WELDAIRY.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   7200
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnPasteFromClipboard 
      Caption         =   "&Paste From Clipboard"
      Height          =   375
      Left            =   4155
      TabIndex        =   3
      Top             =   7200
      Width           =   2010
   End
   Begin VB.Frame Frame2 
      Caption         =   "Well Diary Event Records"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6945
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   10155
      Begin TrueDBGrid80.TDBGrid dbgWellDiary 
         Height          =   6555
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   9885
         _ExtentX        =   17436
         _ExtentY        =   11562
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
         Columns(1).Caption=   "Event Time"
         Columns(1).DataField=   "Event Time"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Event Description"
         Columns(2).DataField=   "Event Description"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1905"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1826"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2196"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2117"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=12330"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=12250"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=0"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=59,.parent=2,.namedParent=61"
         _StyleDefs(21)  =   "FilterBarStyle:id=62,.parent=1,.namedParent=64"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=60,.parent=59"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=63,.parent=62"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=0"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=58,.parent=37,.alignment=0,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=41"
         _StyleDefs(46)  =   "Named:id=29:Normal"
         _StyleDefs(47)  =   ":id=29,.parent=0"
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
         _StyleDefs(63)  =   "Named:id=61:RecordSelector"
         _StyleDefs(64)  =   ":id=61,.parent=30"
         _StyleDefs(65)  =   "Named:id=64:FilterBar"
         _StyleDefs(66)  =   ":id=64,.parent=29"
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Printing"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   10380
      TabIndex        =   5
      Top             =   120
      Width           =   1335
      Begin VB.CommandButton cmdPrintPreview 
         Caption         =   "Print Pre&view"
         Height          =   375
         Left            =   90
         TabIndex        =   6
         Top             =   360
         Width           =   1155
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   10620
      TabIndex        =   4
      Top             =   7200
      Width           =   1095
   End
   Begin VB.CommandButton cmdDeleteEntry 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   7200
      Width           =   1095
   End
   Begin VB.CommandButton cmdEditEntry 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1560
      TabIndex        =   1
      Top             =   7200
      Width           =   1095
   End
   Begin VB.CommandButton cmdAddEntry 
      Caption         =   "&Add..."
      Height          =   390
      Left            =   240
      TabIndex        =   0
      Top             =   7200
      Width           =   1095
   End
End
Attribute VB_Name = "frmWellDiary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rs_WellDiary As ADODB.Recordset
Private DataChanged As Boolean


Private Sub DoUpdate()
  On Error GoTo err_handler
  

  If Not bWriteOK Then Exit Sub
  
  If DataChanged Then
    
    RWEB_Open
    Set rs_WellDiary.ActiveConnection = cnRweb
    rs_WellDiary.Update
    rs_WellDiary.UpdateBatch
    Set rs_WellDiary.ActiveConnection = Nothing
    RWEB_Close
    
  End If
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".GetUserData"
  Resume exit_sub
   
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
        
'   Function called by tdbgrid UnboundReadDataEx event
   
    Dim index As Long, bm As Variant
    
    On Error GoTo err_handler
        
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        bm = rs_WellDiary.Bookmark
        On Error GoTo err_handler
        
        rs_WellDiary.AbsolutePosition = index
        
        Select Case Col
            Case 0
              GetUserData = Format(rs_WellDiary![Dates], "dd-Mmm-yyyy")
            Case 1
              GetUserData = rs_WellDiary!Event_Time
            Case 2
              GetUserData = rs_WellDiary!Event_Description
            Case Else
              '
        End Select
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
   Resume Next 'exit_function
  
End Function


Private Sub btnPasteFromClipboard_Click()
   DoUpdate
   PasteFromClipboard
   loadData
End Sub

Private Sub PasteFromClipboard()
Dim oPaste As PDSIPaste.StdFunctions

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   oPaste.ImportGeoPosition = False     'AS-20140430
   
   oPaste.connectionString = cnRweb.connectionString
   oPaste.HoleID = Current.Well.HoleID              '"{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Well Diary"
   oPaste.UnitStr = Cur_DisplayUnit    '"ImperialUnits_Id"
   oPaste.WellID = Current.Well.ID              '"{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   oPaste.RWEB_Path = sLocalPath 'App.Path & "\"
   
   oPaste.DataTable = "Well_Diary_Table"
   oPaste.PKeyName = "WDAuto"
   oPaste.FKeyID = Current.Well.ID
   oPaste.FKeyName = "WellID"
   
   oPaste.InitGlobals
   
   'Fill data definition
   With oPaste
      .AddColumnDef "Dates", "Date", False, True, False, bIsMandatory:=True
      .AddColumnDef "Event_Time", "Time", False, True, False, bIsMandatory:=True
      .AddColumnDef "Event_Description", "Description", False, False, True, bIsMandatory:=True
   End With
   
   oPaste.InitFormSize (mdiGeois.Width * 0.9), (mdiGeois.Height * 0.9)
   
   oPaste.Paste
   
exit_sub:
   ReleaseObject oPaste
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, Me.Name & ".PasteFromClipboard()"
   Resume exit_sub
Resume

End Sub

Private Sub cmdAddEntry_Click()
On Error GoTo err_handler

  
    Load frmWellDiaryAE
    frmWellDiaryAE.InitialiseAdd
    frmWellDiaryAE.Show vbModal
    
    If frmWellDiaryAE.Retval = ok Then
    
       
        ' The return values have been validated, add the wellid and
        ' Plug sequence and update the database
        rs_WellDiary.AddNew
        
        ReceiveDiaryInfo
        rs_WellDiary.Fields("WDAuto").value = CreateGUID
        rs_WellDiary.Fields("WellId").value = Current.Well.ID
        rs_WellDiary.Update
        DataChanged = True
        
        MaxRow = rs_WellDiary.RecordCount
        
        dbgWellDiary.ReBind
        dbgWellDiary.Bookmark = MakeBookmark(rs_WellDiary.AbsolutePosition)
        
        cmdDeleteEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
        cmdEditEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
        
    
    End If
    
    Unload frmWellDiaryAE
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdAddEntry_Click"
  Resume Next 'exit_sub
        
End Sub

Private Sub cmdCancel_Click()
   DoUpdate
   Unload Me
End Sub

Private Sub cmdDeleteEntry_Click()
On Error GoTo err_handler
   
    Dim dummy As Integer
    Dim bm As String
    Dim nextbm As Variant

    If (MsgBox("Delete this Event?", vbYesNo + vbQuestion, "Event Delete") = vbYes) Then
       nextbm = Get_AfterDelete_BM(rs_WellDiary)
       rs_WellDiary.Delete
       DataChanged = True
       If Not IsNull(nextbm) Then rs_WellDiary.Bookmark = nextbm
       MaxRow = rs_WellDiary.RecordCount
       dbgWellDiary.ReBind
       cmdDeleteEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
       cmdEditEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
       If MaxRow > 0 Then
         rs_WellDiary.Bookmark = nextbm
         dbgWellDiary.Bookmark = MakeBookmark(rs_WellDiary.AbsolutePosition)
       End If
       HandleEmptyGrid
    End If
        
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdDeleteEntry_Click"
  Resume exit_sub
        

End Sub

Private Sub cmdEditEntry_Click()
    
    Dim dummy As Integer
    Dim sMsg As String
    Dim sBM As Variant
    
    ' If there is no current record, then flag an
    ' error box
    
    On Error GoTo err_handler
    
    'Passes the field values for the current record to PersonnelAddEdit form
        Load frmWellDiaryAE
        sBM = rs_WellDiary.Bookmark
        SendDiaryInfo
        frmWellDiaryAE.InitialiseEdit
        frmWellDiaryAE.Show vbModal
        If frmWellDiaryAE.Retval = ok Then
          ' The return values have been validated, update the database
          ' rs_WellDiary.Edit
            ReceiveDiaryInfo
            rs_WellDiary.Update
            DataChanged = True
            dbgWellDiary.ReBind
            rs_WellDiary.Bookmark = sBM 'rs_WellDiary.LastModified
            dbgWellDiary.Bookmark = MakeBookmark(rs_WellDiary.AbsolutePosition)
        End If
     
     
     Unload frmWellDiaryAE
     
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdEditEntry_Click"
  Resume exit_sub
             
End Sub
Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "6AM_Well_Diary"
   Call ConvertGridToExcel(Me, dbgWellDiary, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub cmdPrintPreview_Click()
'Dim RecordSelectionFormula As String
On Error GoTo err_handler

   'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Well_Diary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=DailyOperationSummary LastUomFromRWeb5=ImperialUnits_Id"

   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""DefaultReport=Default_Well_Diary_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=WellDiary"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   

'    DoUpdate
'    ShowStatus "Loading Well Diary Report..."
'    Screen.MousePointer = vbHourglass
'    frmWellDiary.Enabled = False
'    frmCRViewer.ReportName = "diary.rpt"
'    frmCRViewer.RecordSelectionFormula = "({Well_Diary_Table.WellID}= " & SqlReportChar(Current.Well.ID) & ")"
'    Load frmCRViewer
'    ShowStatus "Ready"
'    frmCRViewer.Show vbModal
'    Screen.MousePointer = vbDefault
'    Unload frmCRViewer
'    frmWellDiary.Enabled = True

exit_sub:
   ReleaseObject frmCRViewer
   Exit Sub
  
err_handler:
  Screen.MousePointer = vbDefault
  LogError Err.Number, Err.Description, Me.Name & ".dbgWellDiary_RowColChange"
  Resume exit_sub

End Sub

Private Sub dbgWellDiary_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgWellDiary.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_WellDiary.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgWellDiary_RowColChange"
  Resume exit_sub
 
End Sub
Private Sub dbgWellDiary_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgWellDiary.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_WellDiary.AbsolutePosition = rpos
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgWellDiary_SelChange"
  Resume exit_sub
  
End Sub

Private Sub dbgWellDiary_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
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
    
' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
' Set the approximate scroll bar position. Only
' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
      dbgWellDiary.ApproxCount = MaxRow
      
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".dbgWellDiary_UnboundReadDataEx"
  Resume exit_sub
  
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub


Private Sub HandleEmptyGrid()
 ' Handles the "empty grid = show add/edit form"
 ' Force an addnew if no records present
   On Error Resume Next
    Dim i As Integer
    
    ' Only called if the form is on the screen ie. not if called in initialisation)
    If (rs_WellDiary.RecordCount = 0) And _
            (frmWellDiary.Visible) Then
        If bWriteOK Then
        
            ' We'll prompt the user
            If (MsgBox("There are no Entries. Add one?", vbYesNo, "No Well Diary Events") = vbYes) Then
                cmdAddEntry.SetFocus
                SendKeys "~"
'            Else
'                cmdCancel.SetFocus
'                SendKeys "~"
            End If
        Else
           MsgBox "There are no Entries.", vbOKOnly
           cmdCancel_Click
        End If
         
        
    End If

End Sub

Private Sub ReceiveDiaryInfo()
  ' Receive the current Diary information from the Add/Edit screen
    On Error Resume Next
    rs_WellDiary.Fields("Dates").value = frmWellDiaryAE.dDate
    rs_WellDiary.Fields("Event_Time").value = frmWellDiaryAE.tTime
    rs_WellDiary.Fields("Event_Description").value = frmWellDiaryAE.sEvent

End Sub

Private Sub SendDiaryInfo()
    ' Send the current casing information to the Add/Edit screen
    On Error Resume Next
    frmWellDiaryAE.dDate = rs_WellDiary.Fields("Dates").value
    frmWellDiaryAE.tTime = rs_WellDiary.Fields("Event_Time").value
    frmWellDiaryAE.sEvent = rs_WellDiary.Fields("Event_Description").value

End Sub

Private Sub loadData()

On Error GoTo err_handler

Dim sSql As String

   Set rs_WellDiary = New ADODB.Recordset   'db = OpenDatabase(sdbpathname)
    rs_WellDiary.CursorLocation = adUseClient
    sSql = "SELECT * FROM Well_Diary_Table " _
       & "WHERE [WellId] = " & SqlChar(Current.Well.ID) _
       & " ORDER BY [Dates],Event_Time"
    RWEB_Open
    rs_WellDiary.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rs_WellDiary.ActiveConnection = Nothing
    RWEB_Close
    rs_WellDiary.Properties("Update Criteria") = adCriteriaKey
    
    
   'Set rs_WellDiary = db.OpenRecordset("SELECT * FROM Well_Diary_Table " _
   '                        & "WHERE [HoleID] = " & SqlChar(HoleId) _
   '                        & " ORDER BY [Dates],Event_Time", dbOpenDynaset)
   '
   ' On Error Resume Next
   '   rs_WellDiary.MoveLast
   ' On Error GoTo err_handler
    
    
    
    MaxCol = 3
    MaxRow = rs_WellDiary.RecordCount
    dbgWellDiary.ReBind
    If MaxRow > 0 Then
      rs_WellDiary.MoveLast
      dbgWellDiary.Bookmark = MakeBookmark(rs_WellDiary.AbsolutePosition)
    End If
    
    DataChanged = False
    cmdAddEntry.Enabled = bWriteOK
    cmdDeleteEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
    
    'cmdEditEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
    If Not bWriteOK Then
      cmdEditEntry.Caption = "&View..."
    End If
    cmdEditEntry.Enabled = rs_WellDiary.RecordCount > 0
    
exit_sub:
  RWEB_Close
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".loadData"
  Resume exit_sub
  
End Sub

Private Sub Form_Load()

    Dim sSql As String
    
    On Error GoTo err_handler

   FontFormControls Me
   
    frmWellDiary.Caption = sAppName & "  -  " & Current.Well.Name
    
    Call loadData
    
    ''move code below to function loadData()
    
''    Set rs_WellDiary = New ADODB.Recordset   'db = OpenDatabase(sdbpathname)
''    rs_WellDiary.CursorLocation = adUseClient
''    sSql = "SELECT * FROM Well_Diary_Table " _
''       & "WHERE [WellId] = " & SqlChar(Current.Well.ID) _
''       & " ORDER BY [Dates],Event_Time"
''    RWEB_Open
''    rs_WellDiary.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
''    Set rs_WellDiary.ActiveConnection = Nothing
''    RWEB_Close
''    rs_WellDiary.Properties("Update Criteria") = adCriteriaKey
''
''
''   'Set rs_WellDiary = db.OpenRecordset("SELECT * FROM Well_Diary_Table " _
''   '                        & "WHERE [HoleID] = " & SqlChar(HoleId) _
''   '                        & " ORDER BY [Dates],Event_Time", dbOpenDynaset)
''   '
''   ' On Error Resume Next
''   '   rs_WellDiary.MoveLast
''   ' On Error GoTo err_handler
''
''
''
''    MaxCol = 3
''    MaxRow = rs_WellDiary.RecordCount
''    dbgWellDiary.ReBind
''    If MaxRow > 0 Then
''      rs_WellDiary.MoveLast
''      dbgWellDiary.Bookmark = MakeBookmark(rs_WellDiary.AbsolutePosition)
''    End If
''
''    DataChanged = False
''    cmdAddEntry.Enabled = bWriteOK
''    cmdDeleteEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
''
''    'cmdEditEntry.Enabled = bWriteOK And rs_WellDiary.RecordCount > 0
''    If Not bWriteOK Then
''      cmdEditEntry.Caption = "&View..."
''    End If
''    cmdEditEntry.Enabled = rs_WellDiary.RecordCount > 0
    
    'xCentre Me
    
exit_sub:
  RWEB_Close
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
            
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_WellDiary.Close
  Set rs_WellDiary = Nothing
End Sub

