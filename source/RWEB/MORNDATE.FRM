VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmMorningDate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Daily Geological Report Setup"
   ClientHeight    =   7635
   ClientLeft      =   2235
   ClientTop       =   1425
   ClientWidth     =   7365
   ControlBox      =   0   'False
   HelpContextID   =   42
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7635
   ScaleWidth      =   7365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   4275
      MaskColor       =   &H00FF00FF&
      Picture         =   "MORNDATE.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   7140
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton cmdChart 
      Caption         =   "Time vs Depth Chart..."
      Height          =   375
      Left            =   1560
      TabIndex        =   12
      Top             =   7140
      Width           =   1935
   End
   Begin VB.Frame Frame3 
      Caption         =   "Reporting Period"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   7125
      Begin VB.OptionButton opt6AM 
         Caption         =   "6 AM to 6 AM"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   540
         Width           =   2415
      End
      Begin VB.OptionButton optMidnight 
         Caption         =   "Midnight to Midnight"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   2415
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   6000
      TabIndex        =   8
      Top             =   7140
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   4680
      TabIndex        =   7
      Top             =   7140
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Edit Existing Daily Geological Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5085
      Left            =   120
      TabIndex        =   3
      Top             =   1950
      Width           =   7125
      Begin VB.OptionButton optExisting 
         Caption         =   "Edit Existing Report"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   1815
      End
      Begin TrueDBGrid80.TDBGrid dbgExisting 
         Height          =   4605
         Left            =   1950
         TabIndex        =   5
         Top             =   360
         Visible         =   0   'False
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   8123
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
         Columns(1).Caption=   "Report No"
         Columns(1).DataField=   "Report Number"
         Columns(1).NumberFormat=   "General Number"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Midnight Depth (x)"
         Columns(2).DataField=   "Midnight Depth"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "6am  Depth    (x)"
         Columns(3).DataField=   "6am Depth"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1984"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1905"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8193"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1826"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1746"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8193"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2037"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1958"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8193"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2514"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2434"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8193"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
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
         _StyleDefs(20)  =   "RecordSelectorStyle:id=103,.parent=2,.namedParent=105"
         _StyleDefs(21)  =   "FilterBarStyle:id=106,.parent=1,.namedParent=108"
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
         _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=104,.parent=103"
         _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=107,.parent=106"
         _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=50,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=38,.alignment=3"
         _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=39,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=41"
         _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=54,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=38,.alignment=3"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=39,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=41"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=58,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=38,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=39,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=41"
         _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=62,.parent=37,.alignment=2,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=38,.alignment=3"
         _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=39,.alignment=3"
         _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=41"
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
         _StyleDefs(67)  =   "Named:id=105:RecordSelector"
         _StyleDefs(68)  =   ":id=105,.parent=30"
         _StyleDefs(69)  =   "Named:id=108:FilterBar"
         _StyleDefs(70)  =   ":id=108,.parent=29"
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "New Daily Geological Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   120
      TabIndex        =   0
      Top             =   1140
      Width           =   7125
      Begin MSComCtl2.DTPicker txtnew 
         Height          =   315
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043331
         CurrentDate     =   36518
      End
      Begin VB.OptionButton optNew 
         Caption         =   "Enter New Date"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmMorningDate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 42
Option Explicit


Public dDate As Date
Public lExistingSequence As String
Public bNewDate As Boolean
Public Retval As Integer
Private ThisModule As String
Private rs_Existing As ADODB.Recordset
Private DataChanged As Boolean

'UOM conversion
Public cu As UOM
Private stbl As String
Private fld As ADODB.Field

Private bLoading As Boolean

Private Sub DO_LOAD()
Dim sSql As String
Dim sCap As String
Dim oRS As ADODB.Recordset

   On Error GoTo err_handler
    
   bLoading = True

   sSql = "SELECT ReportPeriod FROM tblAdmin "
   Set oRS = New ADODB.Recordset
   RWEB_Open
   oRS.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         If Not IsNull(oRS.Fields("ReportPeriod").Value) Then
            If oRS.Fields("ReportPeriod").Value = 1 Then
               opt6AM.Value = True
            End If
         End If
      End If
   End If
   
   opt6AM.Enabled = False 'bWriteOK And modMain.blnWriteMorningReport
   optMidnight.Enabled = False 'bWriteOK And modMain.blnWriteMorningReport
   
    DataChanged = False
    
    'Set the Form Controls
    dbgExisting.Visible = False
    txtnew.Format = dtpCustom
    txtnew.Value = Format(Date, "dd-Mmm-yyyy")
    
    'AS-20130729 fix default date if Midnite to Midnite
    If opt6AM.Value Then
      txtnew.Value = Format(Date, "dd-Mmm-yyyy")
    Else
      txtnew.Value = Format(Date - 1, "dd-Mmm-yyyy")
    End If
    
    'frmMorningDate.Height = 3180
    'Frame2.Height = 975
    'btnOK.Top = 2280
    'btnOK.Left = 3240
    'btnCancel.Top = 2280
    'btnCancel.Left = 4680
    'btnDelete.Top = 2280
    'btnDelete.Left = 240
    'btnDelete.Enabled = False
    'optExisting.Value = True
    dbgExisting.Enabled = True


 '   sSQL = "SELECT * FROM Morning_Report_Table " _
 '          & "WHERE [Well Sequence] = " & Str$(WellID) _
 '          & " ORDER BY Report_Number"
 
    sSql = "SELECT [Report_Date], Report_Number, Midnight_Depth, Six_am_Depth, MRAuto " _
      & " FROM Morning_Report_Table " _
      & " WHERE HoleId = " & SqlChar(Current.Well.HoleID) _
      & " ORDER BY Report_Number"

 
 '  Set db = OpenDatabase(sdbpathname)
 '  Set rs_Existing = db.OpenRecordset(sSQL, dbOpenDynaset)
    Set rs_Existing = New ADODB.Recordset
    rs_Existing.CursorLocation = adUseClient
    RWEB_Open
    rs_Existing.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Existing.Properties("Update Criteria") = adCriteriaKey
    Set rs_Existing.ActiveConnection = Nothing
    RWEB_Close
    
       
 '  On Error Resume Next
 '  rs_Existing.MoveLast
 '  On Error GoTo err_handler
 

    
    MaxRow = rs_Existing.RecordCount
    MaxCol = 4
    dbgExisting.ReBind
    If MaxRow > 0 Then
      rs_Existing.MoveLast
      dbgExisting.Bookmark = MakeBookmark(rs_Existing.AbsolutePosition)
    End If
    
   dbgExisting.Visible = (MaxRow > 0)
   optNew.Value = (MaxRow = 0)
   optExisting.Value = (MaxRow > 0)
   optExisting.Enabled = (MaxRow > 0)
   txtnew.Enabled = (MaxRow = 0) And bWriteOK And modMain.blnWriteMorningReport
   txtnew.CustomFormat = "dd-MMM-yyyy"

   btnOK.Caption = IIf(MaxRow = 0, "C&reate...", "&Edit...")
   If MaxRow = 0 And (Not bWriteOK) Or (Not modMain.blnWriteMorningReport) Then btnOK.Enabled = False
    
   If (Not bWriteOK) Or (Not modMain.blnWriteMorningReport) Then
      btnOK.Caption = "&View..."
   End If
    
    btnDelete.Enabled = MaxRow > 0 And bWriteOK And modMain.blnWriteMorningReport
    optNew.Enabled = bWriteOK And modMain.blnWriteMorningReport
    
exit_sub:
   bLoading = False
   Set rs_Existing.ActiveConnection = Nothing
   ReleaseObject oRS
   RWEB_Close
   Exit Sub
    
err_handler:
   ThisModule = Me.Name & ".DO_LOAD"
   LogError Err.Number, Err.Description, ThisModule
   Resume Next 'exit_sub
  
End Sub


Private Sub btnCancel_Click()

    On Error GoTo err_handler
    
    If DataChanged Then
        RWEB_Open
        Set rs_Existing.ActiveConnection = cnRweb
        rs_Existing.UpdateBatch
        'Set rs_Existing.ActiveConnection = Nothing
        'RWEB_Close
    End If
    
exit_sub:
    If Not (rs_Existing Is Nothing) Then
        Set rs_Existing.ActiveConnection = Nothing
    End If
    RWEB_Close
    Unload Me
    Exit Sub
    
err_handler:
    Resume exit_sub
    
End Sub

Private Sub btnDelete_Click()
Dim i As Integer
Dim nextbm As Variant
Dim bInTrans As Boolean
Dim sErr As String
Dim lErr As Long

    On Error GoTo err_handler
    'ThisModule = Me.Name & ".btnDelete_Click"

    i = MsgBox("Deleting this report will also delete " & vbCrLf _
        & "all associated lithology and Gas interval data." & vbCrLf _
        & vbCrLf & "Are you sure you want to delete this report?", vbYesNo + vbQuestion, "Delete report")
    If i = vbYes Then
        i = MsgBox("You are about to delete Report_Number " _
            & rs_Existing!Report_Number & vbCrLf _
            & "Are you sure you want to delete this report?", vbYesNo + vbQuestion, "Delete Report")
        If i = vbYes Then
        
            RWEB_Open
            Set rs_Existing.ActiveConnection = cnRweb
            rs_Existing.UpdateBatch
            'Set rs_Existing.ActiveConnection = Nothing
            
            nextbm = Get_AfterDelete_BM(rs_Existing)
            
            cnRweb.BeginTrans
            bInTrans = True
            
            If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
               NavDeleteForeignKey "Morning_Report_Table", rs_Existing.Fields("MRAuto").Value, 0, False, False
            End If
            rs_Existing.Delete
            DataChanged = False 'True
            cnRweb.CommitTrans
            
            rs_Existing.UpdateBatch
            bInTrans = False

            Set rs_Existing.ActiveConnection = Nothing
            RWEB_Close
            
            MaxRow = rs_Existing.RecordCount
            dbgExisting.ReBind
            If MaxRow > 0 Then
                rs_Existing.Bookmark = nextbm
                dbgExisting.Bookmark = MakeBookmark(rs_Existing.AbsolutePosition)
            End If
            dbgExisting.Visible = (MaxRow > 0)
            optNew.Value = (MaxRow = 0)
            txtnew.Enabled = (MaxRow = 0)
            optExisting.Enabled = (MaxRow > 0)
            txtnew.CustomFormat = "dd-MMM-yyyy"
            btnOK.Caption = IIf(MaxRow = 0, "C&reate...", "&Edit...")
        'Else
        '    Exit Sub
        End If
    'Else
    '    Exit Sub
    End If


exit_sub:
    Set rs_Existing.ActiveConnection = Nothing
    RWEB_Close
    Exit Sub
  
err_handler:
    lErr = Err.Number
    sErr = Err.Description
    
    If bInTrans Then
        cnRweb.RollbackTrans
        bInTrans = False
    End If
    
    LogError lErr, sErr, Me.Name & ".btnDelete_Click"
    Resume exit_sub
  
End Sub

Private Sub btnOK_Click()


    Dim sMsg As String
    Dim sSql As String
    Dim iInt As Integer
    Dim i As Integer
 '  Dim rsMud As adodb.Recordset
    Dim rpos As Long
    Dim X As Integer
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnOK_Click"
    
    frmMorningDate.bNewDate = False
    bEditMorning = True
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Morning Report Form...")
    If (optNew.Value) Then
    ' New Date is valid
      frmMorningDate.dDate = txtnew
      frmMorningDate.bNewDate = True
      bEditMorning = False
      'Screen.MousePointer = vbHourglass
      'ShowStatus ("Checking Data for New Report..")
    ' A new date should be unique
      If Not rs_Existing.EOF And Not rs_Existing.BOF Then
        rs_Existing.Filter = "[Report_Date]= " _
         & SqlChar(Format(frmMorningDate.dDate, "dd-Mmm-yyyy"))
        If rs_Existing.RecordCount > 0 Then 'record found
          bExistingDate = True
          If bExistingDate Then
            i = MsgBox("A report for this date already exists." & vbCrLf & _
               "Create a second report?", vbYesNo + vbQuestion, "R-WEB")
            If i = vbYes Then
              If Right(rs_Existing!Report_Number, 2) = ".5" Then
                MsgBox "It appears that two reports exist for this date already! Please choose another date!", 48, "Try Again"
                Exit Sub
              Else
                bExistingReportNo = rs_Existing!Report_Number
                bNewReportNumber = bExistingReportNo + 0.5
   '            Existing Date valid
                bExistingDate = True
                frmMorningDate.dDate = rs_Existing![Report_Date]
   '            frmMorningDate.lExistingSequence = rs_Existing![MRAuto]
              End If
            Else
              Exit Sub
            End If
          End If
        Else
          bExistingDate = False
        End If
        
        rs_Existing.Filter = ""
        
      Else
        bExistingDate = False
      End If
    Else
      If Not rs_Existing.EOF Then
        bExistingReportNo = rs_Existing!Report_Number
        bExistingDate = True
        frmMorningDate.dDate = rs_Existing![Report_Date]
        frmMorningDate.lExistingSequence = rs_Existing![mrAuto]
      End If
    End If
    
 
  
    If (Retval = ok) Then
        If bNewDate Then
        On Error Resume Next
        rs_Existing.MoveLast
        On Error GoTo err_handler
        If rs_Existing.EOF And Not bExistingDate Then
            bNewReportNumber = 1
        ElseIf Not bExistingDate Then
            bNewReportNumber = rs_Existing!Report_Number + 1
        End If
         X = MsgBox("You are creating NEW REPORT # " & bNewReportNumber & _
                " For the " & txtnew & ".", vbInformation + vbOKCancel, "Create New Report")
        If X = vbOK Then
            Screen.MousePointer = vbHourglass
            ShowStatus ("Creating daily report for " & CStr(dDate) & "...")
        ElseIf X = vbCancel Then
            Exit Sub
        End If
        Else
            Screen.MousePointer = vbHourglass
            ShowStatus ("Loading daily report for " & CStr(dDate) & "...")
        End If
        rpos = MaxRow
        If MaxRow > 0 Then rpos = rs_Existing.AbsolutePosition
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmMorning.Show vbModal, Me
        DO_LOAD
        If rpos > 0 Then
          rs_Existing.AbsolutePosition = rpos
          dbgExisting.Bookmark = MakeBookmark(rpos)
        End If
        On Error Resume Next
        dbgExisting.SetFocus
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule

  Resume exit_sub
Resume
End Sub

Private Sub cmdChart_Click()
  Dim frmTimeDepthChart1 As frmTimeDepthChart
  Set frmTimeDepthChart1 = New frmTimeDepthChart
  frmTimeDepthChart1.Show vbModal
  Set frmTimeDepthChart1 = Nothing
End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "6AM_Report"
   Call ConvertGridToExcel(Me, dbgExisting, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgexisting_Click()
    optNew.Value = False
    txtnew.Enabled = bWriteOK And modMain.blnWriteMorningReport 'True
    optExisting.Value = True
End Sub



Private Sub dbgexisting_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".dbgexisting_RowColChange"
  
  rpos = IndexFromBookmark(dbgExisting.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Existing.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub dbgexisting_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".dbgexisting_SelChange"
  
  rpos = IndexFromBookmark(dbgExisting.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Existing.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub


Private Sub dbgExisting_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    ThisModule = Me.Name & ".dbgExisting_UnboundReadDataEx"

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
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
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
     dbgExisting.ApproxCount = MaxRow
     
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  


End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Existing.Close
  Set rs_Existing = Nothing
  Set cu = Nothing
  
  
End Sub


Private Sub opt6AM_Click()
'   If bLoading Then
'      Exit Sub
'   End If
'
'   On Error GoTo err_handler
'
'   RWEB_Open
'   cnRweb.Execute "UPDATE tblAdmin SET ReportPeriod=1"
'   RWEB_Close
'
'exit_sub:
'   RWEB_Close
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".opt6AM_Click()"
'   Resume exit_sub
End Sub

Private Sub optMidnight_Click()
'   If bLoading Then
'      Exit Sub
'   End If
'
'   On Error GoTo err_handler
'
'   RWEB_Open
'   cnRweb.Execute "UPDATE tblAdmin SET ReportPeriod=0"
'   RWEB_Close
'
'exit_sub:
'   RWEB_Close
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".optMidnight_Click()"
'   Resume exit_sub
End Sub

Private Sub txtNew_Click()
    optNew.Value = True
    txtnew.Enabled = True
    optExisting.Value = False
    btnOK.Caption = "Create..."
End Sub

Private Sub Form_Load()
  Dim sCap As String
  
   On Error GoTo err_handler

   FontFormControls Me
    
' set units conversion object
  Set cu = New UOM
  cu.connectionString = cnRweb.connectionString
  cu.Load cu.connectionString, Cur_DisplayUnit
  stbl = "Morning_Report_Table"
    
    
  DO_LOAD
     
' set units labels on grid-column headings
'
' Midnight depth
  Set fld = rs_Existing.Fields("Midnight_Depth")
  sCap = dbgExisting.Columns(2).Caption
  dbgExisting.Columns(2).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)

' Morning depth
  Set fld = rs_Existing.Fields("Six_am_Depth")
  sCap = dbgExisting.Columns(3).Caption
  dbgExisting.Columns(3).Caption = Mid(sCap, 1, InStr(sCap, _
    "(x")) & cu.Label(stbl, fld.Name) & Mid(sCap, InStr(sCap, "(x") + 2)
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
    
End Sub

Private Sub optNew_Click()
    optExisting.Value = False
    dbgExisting.Enabled = True
    txtnew.Enabled = True
    btnDelete.Enabled = rs_Existing.RecordCount > 0 And bWriteOK And modMain.blnWriteMorningReport
    btnOK.Caption = "Create..."
End Sub

Private Sub optExisting_Click()
    optNew.Value = False
    dbgExisting.Visible = True
    txtnew.Enabled = True
    dbgExisting.Enabled = True
    btnDelete.Enabled = bWriteOK And modMain.blnWriteMorningReport
    btnOK.Caption = "Edit..."
    'frmMorningDate.Height = 5520
    'Frame2.Height = 3255
    'btnOK.Top = 4560
    'btnOK.Left = 3240
    'btnCancel.Top = 4560
    'btnCancel.Left = 4680
    'btnDelete.Top = 4560
    'btnDelete.Left = 240
End Sub

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
   Dim index As Long, savebm As Variant
   Dim X As Variant

    On Error GoTo err_handler
    ThisModule = Me.Name & ".GetUserData"
        
'   Figure out which recordset row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
       Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        savebm = rs_Existing.Bookmark
        On Error GoTo err_handler
        
        rs_Existing.AbsolutePosition = index
    
        Select Case Col
            Case 0
              GetUserData = Format(rs_Existing![Report_Date], "dd-Mmm-yyyy")
            Case 1
              GetUserData = rs_Existing!Report_Number
            Case 2
              Set fld = rs_Existing.Fields("Midnight_Depth")
              X = cu.getX(stbl, fld.Name, fld.Value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case 3
              Set fld = rs_Existing.Fields("Six_am_Depth")
              X = cu.getX(stbl, fld.Name, fld.Value)
              GetUserData = IIf(IsNull(X), Null, Format(X, "0.00"))
            Case Else
              'this should not have happened!
        End Select
    End If
    
    On Error Resume Next
    rs_Existing.Bookmark = savebm
    
exit_function:
  Exit Function
  
err_handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
  
End Function



