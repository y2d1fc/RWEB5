VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmWellCopyBatch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Batch Copy Well"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6030
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   1500
      TabIndex        =   2
      Top             =   2445
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3075
      TabIndex        =   1
      Top             =   2445
      Width           =   1215
   End
   Begin VB.TextBox txtWell 
      DataField       =   "Well"
      Height          =   315
      HelpContextID   =   650
      Left            =   2220
      MaxLength       =   50
      TabIndex        =   0
      Tag             =   "Enter Well Name"
      Top             =   840
      Width           =   2535
   End
   Begin TrueDBGrid80.TDBGrid dbProjects 
      Height          =   315
      Left            =   2220
      TabIndex        =   3
      Top             =   1230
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
   Begin VB.Label lblProject 
      BackStyle       =   0  'Transparent
      Caption         =   "Project"
      Height          =   375
      Left            =   150
      TabIndex        =   10
      Top             =   1290
      Width           =   1095
   End
   Begin VB.Label lblNewWellName 
      BackStyle       =   0  'Transparent
      Caption         =   "New Well Name"
      Height          =   375
      Left            =   150
      TabIndex        =   9
      Top             =   900
      Width           =   1215
   End
   Begin VB.Label lblProcess 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H0000FF00&
      Height          =   375
      Left            =   750
      TabIndex        =   8
      Top             =   1815
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Copying Well"
      Height          =   195
      Left            =   150
      TabIndex        =   7
      Top             =   120
      Width           =   930
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "From Project"
      Height          =   195
      Left            =   150
      TabIndex        =   6
      Top             =   420
      Width           =   885
   End
   Begin VB.Label lblOrigWell 
      BackColor       =   &H0080C0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Copying Well"
      Height          =   255
      Left            =   2220
      TabIndex        =   5
      Top             =   90
      UseMnemonic     =   0   'False
      Width           =   2535
   End
   Begin VB.Label lblOrigProject 
      BackColor       =   &H0080C0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Original &Project"
      Height          =   255
      Left            =   2220
      TabIndex        =   4
      Top             =   390
      UseMnemonic     =   0   'False
      Width           =   2535
   End
End
Attribute VB_Name = "frmWellCopyBatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim colCopyID As CCopyIDs
Dim colCopySidetrackIDs As CCopyIDs
Dim sWellBefore As String

Dim colDescribedTable As Collection
Dim bPerformingCopy As Boolean
Dim bCancelCopy As Boolean

Dim xProject As XArrayDB
Dim cu As PDSIUOM.UOM

Private Sub db_Load_Projects()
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
    xProject(0, 0) = Current.Project.ID
    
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

Private Sub CancelButton_Click()
   If Not bPerformingCopy Then
      Unload Me
      Exit Sub
   End If
   
   If MsgBox("Are you sure you want to stop the Well Copy process?", vbQuestion + vbYesNo, "Cancel Well Copy") = vbYes Then
      bCancelCopy = True
   End If
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sCap As String

On Error GoTo err_handler
   
    FontFormControls Me
   
    bPerformingCopy = False
    bCancelCopy = False
   
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
   
    txtWell.Text = "NEW WELL"
    sWellBefore = ""
   
    db_Load_Projects
   
    sSql = "SELECT Well,Rig_RT_above_Datum FROM Well_Table"
    sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
    Set rs = New ADODB.Recordset
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.State = adStateOpen Then
        If Not rs.EOF Then
            If Not IsNull(rs.fields("Well").value) Then
                sWellBefore = rs.fields("Well").value
            End If
        End If
    End If
   
    lblOrigWell.Caption = sWellBefore
    On Error Resume Next
    lblOrigProject.Caption = dbProjects.Columns(0).Text
   
    Me.Caption = "Batch Copy Well " & sWellBefore
exit_sub:
    ReleaseObject rs
    RWEB_Close
    Exit Sub
   
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
    Resume exit_sub
End Sub

Private Sub OKButton_Click()
    CopyWell
End Sub

Private Sub CopyWell()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sNewWellID As String
Dim rsWrite As ADODB.Recordset
Dim lFieldNo As Long
Dim nlFields As Long
Dim sThisProjectID As String
Dim oControl As Control

On Error GoTo err_handler
   
    bPerformingCopy = True
   
    Screen.MousePointer = vbHourglass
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
   
    sSql = "SELECT * FROM Well_Table WHERE Seq = " & SqlChar(Current.Well.ID)
    Set rs = New ADODB.Recordset
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   
    sNewWellID = CreateGUID
    colCopyID.Add Current.Well.ID, sNewWellID
   
    Set rsWrite = New ADODB.Recordset
    rsWrite.open "SELECT * FROM Well_Table WHERE Seq=" & SqlChar(sNewWellID), cnRweb, adOpenForwardOnly, adLockOptimistic, adCmdText
    nlFields = rs.fields.Count
    
    rsWrite.AddNew
    For lFieldNo = 0 To nlFields - 1
        If Not IsNull(rs.fields(lFieldNo).value) Then
            If rs.fields(lFieldNo).Name = "rowguid" Then
            ElseIf rs.fields(lFieldNo).Name = "Seq" Then
                rsWrite.fields(lFieldNo).value = sNewWellID
            ElseIf rs.fields(lFieldNo).Name = "Well" Then
                rsWrite.fields(lFieldNo).value = txtWell.Text   'Well
            ElseIf rs.fields(lFieldNo).Name = "Project_ID" Then
                rsWrite.fields(lFieldNo).value = sThisProjectID 'Project_ID
            Else
                Select Case rs.fields(lFieldNo).Name
                    Case "DataSourceID", "StatusID", "Contract_Operator", "Field", "Permit", "Licence_Number", "State", "UWI", "API", "County", "Province", "Location", "ArchiveFlag", "QC_Flag", "PurposeID", "Basin", "Country_ID"
                        rsWrite.fields(lFieldNo).value = rs.fields(lFieldNo).value
                End Select
            End If
        End If
    Next
    rsWrite.Update
   
'   'Loop through child tables
   If Not bCancelCopy Then
      CopyRelatedTables "Well_Table", Current.Well.ID, sNewWellID, True
   End If
  
    If bCancelCopy Then
        GoTo cancel_process
    End If
   
    cnRweb.CommitTrans
    CopyWellPermissions Current.Well.ID, sNewWellID
   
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

Private Function CheckUpdateByElevationDiff(ByVal sTableName As String, ByVal sFieldName As String) As Boolean
Dim bRet As Boolean

   bRet = False
   On Error GoTo err_handler
   
   sTableName = UCase(sTableName)
   sFieldName = UCase(sFieldName)
   
   Select Case sTableName
      Case "WELL_TABLE"
         Select Case sFieldName
            Case "PLANNED_TD", "POST_DRILL_TD", "GL_ELEVATION", "PLUGBACK_TD_MD" ', "POST_DRILL_TVDSS", "PLANNED_TVDSS", "WATER_DEPTH"
               bRet = True
         End Select
         
      Case "TBLSIDETRACK"
         Select Case sFieldName
            Case "KO_DEPTH", "KO_TVD", "TD_DRILLERMD", "TD_LOGGERMD", "TD_DRILLERTVDRT", "PLANNED_TD_MDRT", "POSTDRILL_TD_MDRT", "PLUGBACK_TD_MD" ', "PLANNED_TD_TVDSS", "POSTDRILL_TD_TVDSS"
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
  
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing

    Do While Not rs.EOF And Not bCancelCopy
        DoEvents
        FKTable = rs.fields(1).value

        For iVar = 1 To colDescribedTable.Count
            If FKTable = colDescribedTable(iVar) Then
                bDescribeTable = False
                Exit For
            End If
        Next
      
        If bDescribeTable Then
            colDescribedTable.Add FKTable
        End If
      
        FKCol = rs.fields(3).value
  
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
                
                If FKTable = "People" Or FKTable = "tblSideTrack" Or FKTable = "Contractors_Table" Then
                    sSql = "SELECT * FROM " & FKTable & " WHERE " & FKCol & " = "
                    If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                       sSql = sSql & SqlChar(RefColVal)
                    Else
                       sSql = sSql & RefColVal
                    End If
                    
                    If FKTable = "tblSideTrack" Then
                        sSql = sSql & " AND Sidetrack = 0 AND ParentHoleId Is Null"
                    End If
                    
                    Set rsData = New ADODB.Recordset
                    rsData.CursorLocation = adUseClient
                    rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
                    Set rsData.ActiveConnection = Nothing
                    
                    Do While Not rsData.EOF And Not bCancelCopy
                        lblProcess.Caption = "Copying [" & FKTable & "] " & rsData.AbsolutePosition & " of " & rsData.RecordCount
                        DoEvents
                       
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
                            Select Case rsData.fields(lFieldNo).Name
                                Case "Lat_Deg", "Lat_Min", "Lat_Sec", "Long_Deg", "Long_Min", "Long_Sec", "Easting", "Northing", "ko_depth", "ko_tvd", "ko_date", "td_drillermd", "td_loggermd", "td_drillertvdrt", "td_datetime"
                                Case Else
                                    If rsData.fields(lFieldNo).Name <> "rowguid" Then
                                        If Not IsNull(rsData.fields(lFieldNo).value) Then
                                            If rsData.fields(lFieldNo).Name = sKeyField Then
                                                rsWrite.fields(lFieldNo).value = sNewPKeyID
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
                                                    rsWrite.fields(lFieldNo).value = rsData.fields(lFieldNo).value
                                                End If
                                            End If
                                        End If
                                    End If
                            End Select
                        Next
                         
                        rsWrite.Update
        
                        If Not bCancelCopy Then
                            CopyRelatedTables FKTable, sOldPKeyID, sNewPKeyID, bFirstPass
                        End If
                          
                        rsData.MoveNext
                    Loop
                End If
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

exit_sub:
   ReleaseObject rsWrite
   ReleaseObject rsData
   ReleaseObject rs
   Exit Sub

err_handler:
    ReleaseObject rsData
    ReleaseObject rs
    Resume exit_sub
    Resume
End Sub
