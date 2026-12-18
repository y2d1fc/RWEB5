VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWellCopy 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Copy Well"
   ClientHeight    =   5340
   ClientLeft      =   2910
   ClientTop       =   5130
   ClientWidth     =   6030
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   65
   Icon            =   "frmWellCopy.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkUpdateComments 
      Caption         =   "Update Comments if RT changed"
      Height          =   405
      Left            =   270
      TabIndex        =   14
      Top             =   3060
      Width           =   2685
   End
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   150
      TabIndex        =   15
      Top             =   3150
      Width           =   5745
      Begin VB.TextBox txtUpdateComments 
         DataField       =   "Well"
         Height          =   315
         HelpContextID   =   650
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   17
         Tag             =   "Enter Well Name"
         Top             =   330
         Width           =   3555
      End
      Begin VB.Label lblUpdateCommnets 
         BackStyle       =   0  'Transparent
         Caption         =   "Prefix comments with"
         Height          =   375
         Left            =   120
         TabIndex        =   16
         Top             =   390
         Width           =   1815
      End
   End
   Begin VB.CheckBox chkRenameOrigWell 
      Caption         =   "Rename existing Well"
      Height          =   405
      Left            =   270
      TabIndex        =   6
      Top             =   1290
      Width           =   1875
   End
   Begin VB.Frame fraRename 
      Height          =   795
      Left            =   150
      TabIndex        =   7
      Top             =   1380
      Width           =   4755
      Begin VB.TextBox txtWellRename 
         DataField       =   "Well"
         Height          =   315
         HelpContextID   =   650
         Left            =   2070
         MaxLength       =   50
         TabIndex        =   9
         Tag             =   "Enter Well Name"
         Top             =   330
         Width           =   2535
      End
      Begin VB.Label lblRename 
         BackStyle       =   0  'Transparent
         Caption         =   "Change name to"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   390
         Width           =   1725
      End
   End
   Begin VB.TextBox txtElevation 
      Height          =   315
      Left            =   2220
      TabIndex        =   13
      Top             =   2730
      Width           =   1455
   End
   Begin VB.TextBox txtWell 
      DataField       =   "Well"
      Height          =   315
      HelpContextID   =   650
      Left            =   2220
      MaxLength       =   50
      TabIndex        =   5
      Tag             =   "Enter Well Name"
      Top             =   870
      Width           =   2535
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3030
      TabIndex        =   20
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   1470
      TabIndex        =   19
      Top             =   4800
      Width           =   1215
   End
   Begin TrueDBGrid80.TDBGrid dbProjects 
      Height          =   315
      Left            =   2220
      TabIndex        =   11
      Top             =   2250
      Width           =   2565
      _ExtentX        =   4524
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
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      TabAcrossSplits =   -1  'True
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=29"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=30,.bgcolor=&H8000000F&,.bold=-1"
      _StyleDefs(11)  =   ":id=2,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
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
      _StyleDefs(39)  =   ":id=29,.parent=0"
      _StyleDefs(40)  =   "Named:id=30:Heading"
      _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(42)  =   ":id=30,.wraptext=-1"
      _StyleDefs(43)  =   "Named:id=31:Footing"
      _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(45)  =   "Named:id=32:Selected"
      _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(47)  =   "Named:id=33:Caption"
      _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(49)  =   "Named:id=34:HighlightRow"
      _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(51)  =   "Named:id=35:EvenRow"
      _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(53)  =   "Named:id=36:OddRow"
      _StyleDefs(54)  =   ":id=36,.parent=29"
      _StyleDefs(55)  =   "Named:id=309:RecordSelector"
      _StyleDefs(56)  =   ":id=309,.parent=30"
      _StyleDefs(57)  =   "Named:id=316:FilterBar"
      _StyleDefs(58)  =   ":id=316,.parent=29"
   End
   Begin VB.Label lblOrigProject 
      BackColor       =   &H0080C0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Original &Project"
      Height          =   255
      Left            =   2220
      TabIndex        =   3
      Top             =   420
      UseMnemonic     =   0   'False
      Width           =   2535
   End
   Begin VB.Label lblOrigWell 
      BackColor       =   &H0080C0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Copying Well"
      Height          =   255
      Left            =   2220
      TabIndex        =   1
      Top             =   120
      UseMnemonic     =   0   'False
      Width           =   2535
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "From Project"
      Height          =   195
      Left            =   150
      TabIndex        =   2
      Top             =   450
      Width           =   885
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Copying Well"
      Height          =   195
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   930
   End
   Begin VB.Label lblProcess 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H0000FF00&
      Height          =   375
      Left            =   720
      TabIndex        =   18
      Top             =   4170
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.Label lblElevation 
      Caption         =   "Rig RT above Datum (x)"
      Height          =   195
      Left            =   150
      TabIndex        =   12
      Top             =   2760
      Width           =   1980
   End
   Begin VB.Label lblNewWellName 
      BackStyle       =   0  'Transparent
      Caption         =   "New Well Name"
      Height          =   375
      Left            =   150
      TabIndex        =   4
      Top             =   930
      Width           =   1215
   End
   Begin VB.Label lblProject 
      BackStyle       =   0  'Transparent
      Caption         =   "Project"
      Height          =   375
      Left            =   150
      TabIndex        =   10
      Top             =   2310
      Width           =   1095
   End
End
Attribute VB_Name = "frmWellCopy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim colCopyID As CCopyIDs
Dim colCopySidetrackIDs As CCopyIDs
Dim dElevationDiff As Double
Dim dOrigElevation As Double
Dim dOrigElevationSI As Double

Dim colDescribedTable As Collection
Dim bPerformingCopy As Boolean
Dim bCancelCopy As Boolean


Dim xProject As XArrayDB
Dim cu As PDSIUOM.UOM


Private Sub CopyWell()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sNewWellID As String
'Dim sNewHoleID As String

Dim rsWrite As ADODB.Recordset
Dim lFieldNo As Long
Dim nlFields As Long
Dim sThisProjectID As String
Dim dNewElevation As Double
Dim dNewElevationSI As Double
Dim oControl As Control

   On Error GoTo err_handler
   
   bPerformingCopy = True
   
   Screen.MousePointer = vbHourglass
   'OKButton.Enabled = False
   For Each oControl In Me.Controls
      oControl.Enabled = False
   Next
   CancelButton.Enabled = True
   CancelButton.MousePointer = vbArrow
   
   sThisProjectID = dbProjects.Columns(0).value
   
   Set colCopyID = New CCopyIDs
   Set colCopySidetrackIDs = New CCopyIDs
   Set colDescribedTable = New Collection
   
   RWEB_Open

   cnRweb.BeginTrans
   
   lblProcess.Enabled = True
   lblProcess.Visible = True
   lblProcess.Caption = "Copying [Well_Table]"
   DoEvents
   
   dNewElevation = CDbl(val(txtElevation.Text))
   dNewElevationSI = cu.storeY("Well_Table", "Rig_RT_above_Datum", dNewElevation)
   dElevationDiff = dNewElevationSI - dOrigElevationSI
   
   
   sSql = "SELECT * FROM Well_Table WHERE Seq = " & SqlChar(Current.Well.ID)
   Set rs = New ADODB.Recordset
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   If chkRenameOrigWell.value = vbChecked Then
      cnRweb.Execute "UPDATE Well_Table SET Well=" & SqlChar(txtWellRename.Text) & " WHERE Seq = " & SqlChar(Current.Well.ID)
   End If
   
   sNewWellID = CreateGUID
   colCopyID.Add Current.Well.ID, sNewWellID
   
'Debug.Print
'Debug.Print "Well_Table" & ", ";
   
   Set rsWrite = New ADODB.Recordset
   rsWrite.open "SELECT * FROM Well_Table WHERE Seq=" & SqlChar(sNewWellID), cnRweb, adOpenForwardOnly, adLockOptimistic, adCmdText
   nlFields = rs.fields.Count
   rsWrite.AddNew
   For lFieldNo = 0 To nlFields - 1

'If rs.Fields(lFieldNo).Type = adDouble Then
'   Debug.Print rs.Fields(lFieldNo).Name & ", ";
'End If
      If rs.fields(lFieldNo).Name = "Rig_RT_above_Datum" Then
         rsWrite.fields(lFieldNo).value = dNewElevationSI
      Else
         If Not IsNull(rs.fields(lFieldNo).value) Then
            If rs.fields(lFieldNo).Name = "rowguid" Then
               'Ignore rowguid
            ElseIf rs.fields(lFieldNo).Name = "Seq" Then
               rsWrite.fields(lFieldNo).value = sNewWellID
            ElseIf rs.fields(lFieldNo).Name = "Well" Then
               rsWrite.fields(lFieldNo).value = txtWell.Text   'Well
            ElseIf rs.fields(lFieldNo).Name = "Project_ID" Then
               rsWrite.fields(lFieldNo).value = sThisProjectID 'Project_ID
            Else
               If dElevationDiff = 0 Then
                  rsWrite.fields(lFieldNo).value = rs.fields(lFieldNo).value
               Else
                  If CheckUpdateByElevationDiff("WELL_TABLE", rs.fields(lFieldNo).Name) = True Then
                     If rs.fields(lFieldNo).value <> 0 Then
                        rsWrite.fields(lFieldNo).value = rs.fields(lFieldNo).value + dElevationDiff
                     Else
                        rsWrite.fields(lFieldNo).value = rs.fields(lFieldNo).value
                     End If
                  Else
                     'If CheckUpdateComment("WELL_TABLE", rs.Fields(lFieldNo).Name) = True Then
                     '   rsWrite.Fields(lFieldNo).Value = txtUpdateComments.Text & vbCrLf & rs.Fields(lFieldNo).Value
                     'Else
                        rsWrite.fields(lFieldNo).value = rs.fields(lFieldNo).value
                     'End If
                  End If
               End If
            End If
         Else
            'If CheckUpdateComment("WELL_TABLE", rs.Fields(lFieldNo).Name) = True Then
            '   rsWrite.Fields(lFieldNo).Value = txtUpdateComments.Text
            'End If
         End If
      End If
   Next
   rsWrite.Update
   
   'Loop through child tables
   If Not bCancelCopy Then
      CopyRelatedTables "Well_Table", Current.Well.ID, sNewWellID, True
   End If
   If Not bCancelCopy Then
      CopyRelatedTables "Well_Table", Current.Well.ID, sNewWellID, False
   End If
   
   If bCancelCopy Then
      GoTo cancel_process
   End If
'GoTo exit_sub
   
'   sSQL = "SELECT * FROM tblSidetrack WHERE HoleID = " & SqlChar(WellID)
'   Set rs = New ADODB.Recordset
'   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'
'   sNewHoleID = CreateGUID
'   Set rsWrite = New ADODB.Recordset
'   rsWrite.Open "SELECT * FROM tblSidetrack WHERE HoleID=" & SqlChar(sNewHoleID), cnRweb, adOpenForwardOnly, adLockOptimistic, adCmdText
'   nlFields = rs.Fields.Count
'   rsWrite.AddNew
'
'   For lFieldNo = 0 To nlFields - 1
'      If rs.Fields(lFieldNo).Name <> "rowguid" Then
'         If Not IsNull(rs.Fields(lFieldNo).Value) Then
'
'            If rs.Fields(lFieldNo).Name = "HoleID" Then
'               rsWrite.Fields(lFieldNo).Value = sNewHoleID
'            ElseIf rs.Fields(lFieldNo).Name = "WellID" Then
'               rsWrite.Fields(lFieldNo).Value = sNewWellID
'            Else
'               rsWrite.Fields(lFieldNo).Value = rs.Fields(lFieldNo).Value
'            End If
'
'         End If
'      End If
'   Next
'   rsWrite.Update
   
   'TODO: update check sum
   'Update well security for this new well
   'sNewWellID
   
   
   cnRweb.CommitTrans
   CopyWellPermissions Current.Well.ID, sNewWellID
   
   'cnRweb.RollbackTrans
   'MsgBox "Well Copied"
   lblProcess.Caption = "Well copy process complete"
   DoEvents
   
   If mdiGeois.tbrMain.Buttons("btnOpenWell").value = tbrPressed Then
      frmSelectWell.ReLoad
   Else
      ShowWellPanel
   End If
      
   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetWellData
         .GetFormationData
         .GetCasingData
         .GetPlugData
         .GetTargetData
         
         .GetLoggingData
         .GetCoringData
         .GetCuttingsData
         .GetLithoData 'ARS-20131007
         .GetFTIRData   'ARS-20140514
         .GetGasData
         .GetBitRunData
         .GetLWDData
         .GetMudData
         
         .GetLessonData
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   
exit_sub:
   ReleaseObject colDescribedTable
   ReleaseObject colCopyID
   ReleaseObject colCopySidetrackIDs
   ReleaseObject rs
   ReleaseObject rsWrite
   
   RWEB_Close
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
   Unload Me
   Exit Sub
   
cancel_process:
   lblProcess.Caption = "Cancelling copy process..."
   DoEvents
   On Error Resume Next
   cnRweb.RollbackTrans
   GoTo exit_sub
   
err_handler:

   LogError Err.Number, Err.Description, Me.Name & ".CopyWell()"
   On Error Resume Next
   cnRweb.RollbackTrans
   Resume exit_sub
   Resume
End Sub


Private Sub CancelButton_Click()
   If Not bPerformingCopy Then
      Unload Me
      Exit Sub
   End If
   
   If MsgBox("Are you sure you want to stop the Well Copy process?", vbQuestion + vbYesNo, "Cancel Well Copy") = vbYes Then
      bCancelCopy = True
   End If
End Sub


Private Sub chkRenameOrigWell_Click()
   lblRename.Enabled = (chkRenameOrigWell.value = vbChecked)
   txtWellRename.Enabled = (chkRenameOrigWell.value = vbChecked)
   If txtWellRename.Enabled Then
      txtWellRename.BackColor = vbWindowBackground
   Else
      txtWellRename.BackColor = vbButtonFace
   End If
End Sub


Private Sub chkUpdateComments_Click()
   lblUpdateCommnets.Enabled = (chkUpdateComments.value = vbChecked)
   txtUpdateComments.Enabled = (chkUpdateComments.value = vbChecked)
   If txtUpdateComments.Enabled Then
      txtUpdateComments.BackColor = vbWindowBackground
   Else
      txtUpdateComments.BackColor = vbButtonFace
   End If
End Sub


Private Sub Form_Load()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sCap As String

   FontFormControls Me

   On Error GoTo err_handler
   
   bPerformingCopy = False
   bCancelCopy = False
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   txtWell.Text = "NEW WELL"
   
   lblRename.Enabled = (chkRenameOrigWell.value = vbChecked)
   txtWellRename.Enabled = (chkRenameOrigWell.value = vbChecked)
   If txtWellRename.Enabled Then
      txtWellRename.BackColor = vbWindowBackground
   Else
      txtWellRename.BackColor = vbButtonFace
   End If
   
   lblUpdateCommnets.Enabled = (chkUpdateComments.value = vbChecked)
   txtUpdateComments.Enabled = (chkUpdateComments.value = vbChecked)
   If txtUpdateComments.Enabled Then
      txtUpdateComments.BackColor = vbWindowBackground
   Else
      txtUpdateComments.BackColor = vbButtonFace
   End If
   
   
   db_Load_Projects
   
   sSql = "SELECT Well,Rig_RT_above_Datum FROM Well_Table"
   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.fields("Well").value) Then
            txtWellRename.Text = rs.fields("Well").value
         End If
         If Not IsNull(rs.fields("Rig_RT_above_Datum").value) Then
            dOrigElevationSI = rs.fields("Rig_RT_above_Datum").value
            dOrigElevation = cu.getX("Well_Table", "Rig_RT_above_Datum", dOrigElevationSI)
         End If
      End If
   End If
   sCap = Mid(lblElevation.Caption, 1, InStr(lblElevation.Caption, _
     "(x")) & cu.Label("Well_Table", "Rig_RT_above_Datum") & " " & Mid(lblElevation.Caption, InStr(lblElevation.Caption, _
     "(x") + 3)
   lblElevation.Caption = sCap
   txtElevation.Text = Format(dOrigElevation, "0.00")
   
   lblOrigWell.Caption = txtWellRename.Text
   On Error Resume Next
   lblOrigProject.Caption = dbProjects.Columns(0).Text
   
   Me.Caption = "Copy Well " & txtWellRename.Text
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub
End Sub


Private Sub Form_Unload(Cancel As Integer)
   ReleaseObject cu
End Sub



Private Sub OKButton_Click()
   CopyWell
End Sub


Private Sub CopyRelatedTables(ByVal sParentTbl As String, ByVal RefColVal As String, ByVal sNewRefColVal As String, ByVal bFirstPass As Boolean)   ', ByVal sParentID As String)
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim sDelTxt As String
Dim iFieldType As Long
Dim sNewPKeyID As String
Dim sOldPKeyID As String
Dim rsWrite As ADODB.Recordset
Dim nlFields As Long
Dim lFieldNo As Long
Dim oCopyID As CCopyID
Dim bReplaceID As Boolean
Dim sReplaceID As String
Dim lRecsAffected As Long
Dim bDescribeTable As Boolean
Dim iVar As Long

   On Error GoTo err_handler

   sSql = "SELECT pt.name,fkt.name,ptc.name,fktc.name " _
      & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
      & " WHERE pt.id = fk.rkeyid " _
      & " AND fkt.id=fk.fkeyid " _
      & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
      & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
      & " AND pt.name = " & SqlChar(sParentTbl)
    
    sSql = sSql & " AND (fkt.name <> 'Well_User_Sec')" 'no need to copy well security table, will be populated later
   If bFirstPass Then
      sSql = sSql & " AND (fkt.name <> 'Lessons_Learnt' AND fkt.name<>'Linked_Docs') "
   Else
      sSql = sSql & " AND (fkt.name = 'Lessons_Learnt' OR fkt.name='Linked_Docs') "
      sSql = sSql & " ORDER BY fkt.name "
   End If
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing

   Do While Not rs.EOF And Not bCancelCopy
      DoEvents
      FKTable = rs.fields(1).value
'bDescribeTable = True

      For iVar = 1 To colDescribedTable.Count
         If FKTable = colDescribedTable(iVar) Then
            bDescribeTable = False
            Exit For
         End If
      Next
      
      If bDescribeTable Then
         colDescribedTable.Add FKTable
      End If
      
'If bDescribeTable Then
'Debug.Print
'Debug.Print FKTable & ", ";
'End If

      FKCol = rs.fields(3).value

      'If StrComp(FKTable, "tblMCores", vbTextCompare) = 0 Then
      '   Stop
      'End If
      'If StrComp(FKTable, "tblMCores", vbTextCompare) = 0 Then
      '   Stop
      'End If
      
'      If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
'         Stop
'      End If
      
      If StrComp(sParentTbl, "Well_Table", vbTextCompare) = 0 Then
         If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
            GoTo TryNext
         End If
         If (StrComp(FKTable, "Dir_Survey_Hdr", vbTextCompare) = 0) Then
            GoTo TryNext
         End If
      Else
         If StrComp(sParentTbl, "tblSidetrack", vbTextCompare) = 0 Then
            If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
               GoTo TryNext
            End If
         End If
      End If
      
      
      If RefColVal <> "" Then
        
         sSql = "SELECT c.Name,c.type " _
            & " FROM sysindexes i, sysobjects o, syscolumns c " _
            & " WHERE o.Name = " & SqlChar(FKTable) _
            & " AND (i.status & 0x800) = 0x800 " _
            & " AND o.ID = i.ID " _
            & " AND o.ID = c.ID " _
            & " AND c.Name=index_col (o.Name, i.IndID, 1)"
         Set rsData = New ADODB.Recordset
         rsData.CursorLocation = adUseClient
         rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         Set rsData.ActiveConnection = Nothing
         If Not rsData.EOF And Not bCancelCopy Then
            sKeyField = rsData.fields(0).value
            iFieldType = rsData.fields(1).value
            
            sSql = "SELECT * FROM " & FKTable & " WHERE " & FKCol & " = "
            'sSQL = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
            If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
               sSql = sSql & SqlChar(RefColVal)
            Else
               sSql = sSql & RefColVal
            End If
            
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            
'If bDescribeTable Then
'   nlFields = rsData.Fields.Count
'
'   For lFieldNo = 0 To nlFields - 1
'      If rsData.Fields(lFieldNo).Type = adDouble Then
'         Debug.Print rsData.Fields(lFieldNo).Name & ", ";
'      End If
'   Next
'End If
'bDescribeTable = False

            Do While Not rsData.EOF And Not bCancelCopy
                     
               lblProcess.Caption = "Copying [" & FKTable & "] " & rsData.AbsolutePosition & " of " & rsData.RecordCount
               DoEvents
               
               'iFieldType (37) = uniqueidentifier
               sNewPKeyID = CreateGUID
               sOldPKeyID = rsData.fields(sKeyField).value
               
               colCopyID.Add sOldPKeyID, sNewPKeyID
               If StrComp(FKTable, "tblSidetrack", vbTextCompare) = 0 Then
                  colCopySidetrackIDs.Add sOldPKeyID, sNewPKeyID
               End If
               
               Set rsWrite = New ADODB.Recordset
               rsWrite.CursorLocation = adUseClient
               sSql = "SELECT * FROM " & FKTable & " WHERE " & FKCol & " = "
               sSql = sSql & SqlChar(sNewPKeyID)
               rsWrite.open sSql, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
               
               rsWrite.AddNew
               
               nlFields = rsData.fields.Count
                     
               For lFieldNo = 0 To nlFields - 1
                  If rsData.fields(lFieldNo).Name <> "rowguid" Then

                     If Not IsNull(rsData.fields(lFieldNo).value) Then
                           
                        If rsData.fields(lFieldNo).Name = sKeyField Then
                           rsWrite.fields(lFieldNo).value = sNewPKeyID
                           'sOldPKeyID = rsData.Fields(lFieldNo).Value
                        ElseIf rsData.fields(lFieldNo).Name = FKCol Then '"WellID" Then
                           rsWrite.fields(lFieldNo).value = sNewRefColVal 'sNewWellID
                        Else
                           If rsData.fields(lFieldNo).Type = adGUID And (StrComp(FKTable, "tblSidetrack", vbTextCompare) <> 0) Then
                              'First check for replacement ID
                              bReplaceID = False
                              sReplaceID = rsData.fields(lFieldNo).value
                              For Each oCopyID In colCopyID
                                 If sReplaceID = oCopyID.OldID Then
                                    sReplaceID = oCopyID.NewID
                                    Exit For
                                 End If
                              Next
                              rsWrite.fields(lFieldNo).value = sReplaceID
                           Else
                              'If FKTable <> 1 Then
                              If rsData.fields(lFieldNo).Type <> adBinary Then
                                 
                                 If dElevationDiff = 0 Then
                                    rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                 Else
                                    If CheckUpdateByElevationDiff(FKTable, rsData.fields(lFieldNo).Name) = True Then
                                       If rsData.fields(lFieldNo).value <> 0 Then
                                          rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value + dElevationDiff
                                       Else
                                          rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                       End If
                                    Else
                                       If CheckUpdateComment(FKTable, rsData.fields(lFieldNo).Name) = True Then
                                          rsWrite.fields(lFieldNo).value = txtUpdateComments.Text & vbCrLf & rsData.fields(lFieldNo).value
                                       Else
                                          rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                       End If
                                    End If
                                 End If
                                 
                              Else
                                 If StrComp(FKTable, "BitRunData", vbTextCompare) <> 0 Then
                                    MsgBox FKTable & "." & rsData.fields(lFieldNo).Name & " [adBinary]"
                                    rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                 Else
                                    If StrComp(rsData.fields(lFieldNo).Name, "SeqNo", vbTextCompare) <> 0 Then
                                       MsgBox FKTable & "." & rsData.fields(lFieldNo).Name & " [adBinary]"
                                       rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                    End If
                                 End If
                              End If
                           End If
                        End If
                     Else  'If Not IsNull(rsData.Fields(lFieldNo).Value) Then
                        
                        If CheckUpdateComment(FKTable, rsData.fields(lFieldNo).Name) = True Then
                           rsWrite.fields(lFieldNo).value = txtUpdateComments.Text
                        End If
                     
                     End If
                  End If
               Next
                 
               rsWrite.Update
'bDescribeTable = False

               If StrComp(FKTable, "tblMLGasData") <> 0 And (StrComp(FKTable, "tblMLData") <> 0) And (StrComp(FKTable, "Well_Formation_Tops_Table") <> 0) And (StrComp(FKTable, "Wireline_Mud_Table") <> 0) Then
                  If Not bCancelCopy Then
                     CopyRelatedTables FKTable, sOldPKeyID, sNewPKeyID, bFirstPass
                  End If
               End If
               
               rsData.MoveNext
            
            Loop
            
         End If
            
         If StrComp(FKTable, "tblSidetrack", vbTextCompare) = 0 Then
            For Each oCopyID In colCopySidetrackIDs
               lRecsAffected = 0
               cnRweb.Execute "UPDATE tblSidetrack SET ParentHoleID=" & SqlChar(oCopyID.NewID) & " WHERE ParentHoleID=" & SqlChar(oCopyID.OldID) & " AND WellID=" & SqlChar(colCopyID(1).NewID), lRecsAffected
            Next
         End If
        
      End If

TryNext:
      rs.MoveNext
    
   Loop

   
'SELECT c.Name,c.type
'FROM sysindexes i, sysobjects o, syscolumns c
'WHERE o.Name = 'tblSidetrack'
'AND (i.status & 0x800) = 0x800
'AND o.ID = i.ID
'AND o.ID = c.ID
'AND c.Name=index_col (o.Name, i.IndID, 1)

'SELECT * FROM tblSidetrack WHERE WellID='0D27AC1F-67A6-4B24-A033-86A0A5CB076E'
exit_sub:
   ReleaseObject rsWrite
   ReleaseObject rsData
   ReleaseObject rs
   Exit Sub

err_handler:
'    lNavErrNo = Err.Number
'    sNavErrSrc = Err.Source
'    sNavErrDesc = Err.Description
'    sNavErrHelpFile = Err.HelpFile
'    lNavErrCtx = Err.HelpContext

    ReleaseObject rsData
    ReleaseObject rs
'    If iLevel = 0 Then
'        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
'    End If
    Resume exit_sub
   Resume
End Sub


Private Function CheckUpdateByElevationDiff(ByVal sTableName As String, ByVal sFieldName As String) As Boolean
Dim bRet As Boolean

   bRet = False
   On Error GoTo err_handler
   
   sTableName = UCase(sTableName)
   sFieldName = UCase(sFieldName)
   
   Select Case sTableName
      Case "WELL_TABLE"
         Select Case sFieldName
            'Case "PLANNED_TD", "POST_DRILL_TD", "GL_ELEVATION", "PLUGBACK_TD_MD", "POST_DRILL_TVDSS", "PLANNED_TVDSS" ', "WATER_DEPTH"
            Case "PLANNED_TD", "POST_DRILL_TD", "GL_ELEVATION", "PLUGBACK_TD_MD" ', "POST_DRILL_TVDSS", "PLANNED_TVDSS", "WATER_DEPTH"
               bRet = True
         End Select
         
      Case "BITRUNDATA"
         Select Case sFieldName
            Case "DEPTHIN", "DEPTHOUT"
               bRet = True
         End Select
   
      Case "CORE_CHIPS_TABLE"
         Select Case sFieldName
            Case "CHIP_DEPTH"
               bRet = True
         End Select
   
      Case "CORE_HEADER_TABLE"
         Select Case sFieldName
            Case "START_DEPTH", "END_DEPTH"
               bRet = True
         End Select
   
      Case "CUTTINGS_DESCRIPTION_HEADER_TABLE"
         Select Case sFieldName
            Case "INTERVAL_TOP_DEPTH", "INTERVAL_BOTTOM_DEPTH"
               bRet = True
         End Select
         
      Case "GAS_TABLE"
         Select Case sFieldName
            Case "GAS_TOP_DEPTH", "GAS_BOTTOM_DEPTH"
               bRet = True
         End Select
         
      Case "INTERVAL_TABLE"
         Select Case sFieldName
            Case "TOP_DEPTH", "BOTTOM_DEPTH"
               bRet = True
         End Select
         
      Case "LESSONS_LEARNT"
         Select Case sFieldName
            Case "LLDepth"
               bRet = True
         End Select
         
      Case "LWD_DATA_ACQUISITION"
         Select Case sFieldName
            Case "START_INTERVAL", "END_INTERVAL"
               bRet = True
         End Select
         
      Case "LWD_HEADER"
         Select Case sFieldName
            Case "LWDCSGSHOE", "LWDPIPTAG"
               bRet = True
         End Select
         
      Case "MORNING_REPORT_TABLE"
         Select Case sFieldName
            Case "MIDNIGHT_DEPTH", "MIDNIGHT_TVDRT", "SIX_AM_DEPTH", "LAG_DEPTH", "CURRENT_TVD", "LASTSURVEYDEPTH"
               bRet = True
         End Select
         
      Case "MR_CALCIMETRY_TABLE"
         Select Case sFieldName
            Case "TOP_DEPTH", "BOTTOM_DEPTH"
               bRet = True
         End Select
         
      Case "MR_SHOWS_TABLE"
         Select Case sFieldName
            Case "TOP_DEPTH", "BOTTOM_DEPTH"
               bRet = True
         End Select
         
      Case "SWC_SHOT_TABLE"
         Select Case sFieldName
            Case "SWC_DEPTH"
               bRet = True
         End Select
         
      Case "TBLMCORES"
         Select Case sFieldName
            Case "CORE_DEPTH"
               bRet = True
         End Select
         
      Case "TBLMLDATA"
         Select Case sFieldName
            Case "DEPTHMD"
               bRet = True
         End Select
      
      Case "TBLMLGASDATA"
         Select Case sFieldName
            Case "LAGDEPTHMD"
               bRet = True
         End Select
      
      Case "TBLSIDETRACK"
         Select Case sFieldName
            'Case "KO_DEPTH", "KO_TVD", "TD_DRILLERMD", "TD_LOGGERMD", "TD_DRILLERTVDRT", "PLANNED_TD_MDRT", "POSTDRILL_TD_MDRT", "PLUGBACK_TD_MD", "PLANNED_TD_TVDSS", "POSTDRILL_TD_TVDSS"
            Case "KO_DEPTH", "KO_TVD", "TD_DRILLERMD", "TD_LOGGERMD", "TD_DRILLERTVDRT", "PLANNED_TD_MDRT", "POSTDRILL_TD_MDRT", "PLUGBACK_TD_MD" ', "PLANNED_TD_TVDSS", "POSTDRILL_TD_TVDSS"
               bRet = True
         End Select
      
      Case "WELL_ABANDONMENT_PLUG_TABLE"
         Select Case sFieldName
            Case "BOTTOM", "TOP_PLUG"
               bRet = True
         End Select
      
      Case "WELL_CASING_TABLE"
         Select Case sFieldName
            Case "SHOE", "SHOE_DEPTH_TVDRT", "HOLE_DEPTH", "HOLE_DEPTH_TVDRT", "TEST_DEPTH"
               bRet = True
         End Select
      
      Case "WELL_FORMATION_TOPS_TABLE"
         Select Case sFieldName
            Case "DEPTH_PROGNOSIS_MD", "DEPTH_PROGNOSIS_TVD", "ACTUAL_PROGNOSIS_MD", "ACTUAL_PROGNOSIS_TVD"
               bRet = True
         End Select
      
      Case "WELL_TARGETS_TABLE"
         Select Case sFieldName
            Case "TARGET_TVD", "TARGET_MD"
               bRet = True
         End Select
      
      Case "WIRELINE_HEADER_TABLE"
         Select Case sFieldName
            Case "DRILLERS_DEPTH", "LOGGERS_DEPTH", "DRILLERS_SHOE_DEPTH", "LOGGERS_SHOE_DEPTH", "MAX_BHT_DEPTH", "DEVIATION_DEPTH", "LOGGERS_DEPTHTVD"
               bRet = True
         End Select
      
      Case "WIRELINE_PRESSURE_DATA_TABLE"
         Select Case sFieldName
            'Case "PRETEST_DEPTH_MD", "PROGRAMMED_DEPTH_MD", "PRETEST_DEPTH_TVDSS", "PROGRAMMED_DEPTH_TVDSS"
            Case "PRETEST_DEPTH_MD", "PROGRAMMED_DEPTH_MD" ', "PRETEST_DEPTH_TVDSS", "PROGRAMMED_DEPTH_TVDSS"
               bRet = True
         End Select
         
      Case "WIRELINE_PRESSURE_GRADIENT_TABLE"
         Select Case sFieldName
            Case "DEPTHSTART", "DEPTHEND"
               bRet = True
         End Select
         
      Case "WIRELINE_RUN_TABLE"
         Select Case sFieldName
            Case "LOG_FROM_DEPTH", "LOG_TO_DEPTH", "REPEAT_FROM_DEPTH", "REPEAT_TO_DEPTH", "MAXBHTDEPTH"
               bRet = True
         End Select
      
   End Select
   
exit_function:
   CheckUpdateByElevationDiff = bRet
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CheckUpdateByElevationDiff()"
   Resume exit_function
End Function


Private Function CheckUpdateComment(ByVal sTableName As String, ByVal sFieldName As String) As Boolean
Dim bRet As Boolean

   bRet = False
   On Error GoTo err_handler
   
   If dElevationDiff = 0 Then
      Exit Function
   End If
   
   sTableName = UCase(sTableName)
   
   Select Case sTableName
      'Case "WELL_TABLE"
      '   If StrComp(sFieldName, "Drilling_Summary", vbTextCompare) = 0 Then
      '      bRet = True
      '   End If
         
      Case "BITRUNDATA", "CORE_CHIPS_TABLE", "CORE_HEADER_TABLE", "CUTTINGS_DESCRIPTION_HEADER_TABLE", "INTERVAL_TABLE"
         If StrComp(sFieldName, "Comments", vbTextCompare) = 0 Then
            bRet = True
         End If
      
      Case "LWD_DATA_ACQUISITION", "LWD_HEADER", "SWC_SHOT_TABLE", "TBLMCORES", "WELL_FORMATION_TOPS_TABLE", "WIRELINE_HEADER_TABLE", "WIRELINE_PRESSURE_DATA_TABLE", "WIRELINE_RUN_TABLE"
         If StrComp(sFieldName, "Comments", vbTextCompare) = 0 Then
            bRet = True
         End If
   
      Case "GAS_TABLE", "LESSONS_LEARNT", "MR_CALCIMETRY_TABLE", "TBLMLDATA", "TBLMLGASDATA", "TBLSIDETRACK", "WELL_ABANDONMENT_PLUG_TABLE", "WELL_CASING_TABLE"
         'Nothing here
         
      Case "WELL_TARGETS_TABLE", "WIRELINE_PRESSURE_GRADIENT_TABLE"
         'Nothing here
         
      Case "MORNING_REPORT_TABLE"
         If StrComp(sFieldName, "Remarks", vbTextCompare) = 0 Then
            bRet = True
         End If
         
      Case "MR_SHOWS_TABLE"
         If StrComp(sFieldName, "Shows", vbTextCompare) = 0 Then
            bRet = True
         End If
         
   End Select
   
exit_function:
   CheckUpdateComment = bRet
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CheckUpdateComment()"
   Resume exit_function
End Function


Private Sub db_Load_Projects()
'==============================================================================
'Description: Load Projects from the database
'
'Date             Programmer     Comments
'29/07/2003       Wei Nang       Initial Creation
'==============================================================================
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

Dim cItem As TrueDBGrid80.ValueItem

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSql = "Select Project_ID, Project_Name " _
         & "From Well_Projects " _
         & "order by Project_Name"
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

    InitGridCombo dbProjects
    dbProjects.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    rs_Recordset.MoveFirst
    Do While Not rs_Recordset.EOF
        cItem.value = rs_Recordset!Project_Id
        cItem.DisplayValue = rs_Recordset!Project_Name
        dbProjects.Columns(0).ValueItems.Add cItem
        rs_Recordset.MoveNext
    Loop

    Set xProject = New XArrayDB
    xProject.ReDim 0, 0, 0, 0
        
    'Current project
    dbProjects.Columns(0).defaultValue = Current.Project.ID
    'If Not IsNull(rs_WDS.Fields("Project_Id")) And dbProjects.Columns(0).ValueItems.Count > 0 Then
    '    xProject(0, 0) = rs_WDS.Fields("Project_Id")
    'Else
        xProject(0, 0) = Current.Project.ID
    'End If
    
    
    
   Set dbProjects.Array = xProject
    dbProjects.ReBind

   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub

Private Sub CopyWellPermissions(ByVal FromWellId As String, ByVal ToWellId As String)
    
    Dim objSecFacade As PDSISecurity2.clsSecurityFacade
    Set objSecFacade = New PDSISecurity2.clsSecurityFacade
    objSecFacade.Init cnRweb.connectionString
        
    Dim objPermissions As PDSISecurity2.clsModuleAccessCol
    Set objPermissions = objCurrentUser.GetWellModuleAccess(FromWellId)
    
    Dim objCopiedPermissions As PDSISecurity2.clsModuleAccessCol
    Set objCopiedPermissions = New PDSISecurity2.clsModuleAccessCol
    objCopiedPermissions.WellID = ToWellId
    objCopiedPermissions.User = objCurrentUser
    objCopiedPermissions.SetReadAccess objPermissions.GetReadAccess()
    objCopiedPermissions.SetWriteAccess objPermissions.GetWriteAccess()
           
    Dim objSecMngr As PDSISecurity2.clsSecurityManager
    Set objSecMngr = objSecFacade.GetSecurityManager()
    objSecMngr.SaveOrUpdateModuleAccessCol objCopiedPermissions
    
    objCurrentUser.AddWellPermission ToWellId
    
End Sub
