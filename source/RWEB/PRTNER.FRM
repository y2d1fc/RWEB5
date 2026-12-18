VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmPartner 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Interests"
   ClientHeight    =   6360
   ClientLeft      =   1860
   ClientTop       =   2235
   ClientWidth     =   5805
   ControlBox      =   0   'False
   HelpContextID   =   44
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6360
   ScaleWidth      =   5805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExportToExcel 
      Height          =   375
      Left            =   3345
      MaskColor       =   &H00FF00FF&
      Picture         =   "PRTNER.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   5880
      UseMaskColor    =   -1  'True
      Width           =   375
   End
   Begin VB.CommandButton btnOK 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   4680
      TabIndex        =   12
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnAddPArtner 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnEditPartner 
      Caption         =   "&Edit..."
      Height          =   375
      Left            =   1200
      TabIndex        =   10
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2280
      TabIndex        =   9
      Top             =   5880
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Interests"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4665
      Left            =   120
      TabIndex        =   7
      Top             =   1080
      Width           =   5565
      Begin TrueDBGrid80.TDBGrid dbgPartners 
         Height          =   4215
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   7435
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Partner"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Block Interest"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Participating Interest"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).AnchorRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3387"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3307"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=2223"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2143"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=516"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=2699"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=2619"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=516"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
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
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4,.alignment=2"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=2,.bold=-1"
         _StyleDefs(32)  =   ":id=21,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(33)  =   ":id=21,.fontname=MS Sans Serif"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=28,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12,.alignment=2,.bold=-1"
         _StyleDefs(38)  =   ":id=25,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(39)  =   ":id=25,.fontname=MS Sans Serif"
         _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13,.alignment=3"
         _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=40,.parent=11,.alignment=3,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12,.alignment=2,.bold=-1"
         _StyleDefs(44)  =   ":id=37,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(45)  =   ":id=37,.fontname=MS Sans Serif"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13,.alignment=3"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(48)  =   "Named:id=29:Normal"
         _StyleDefs(49)  =   ":id=29,.parent=0"
         _StyleDefs(50)  =   "Named:id=30:Heading"
         _StyleDefs(51)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(52)  =   ":id=30,.wraptext=-1"
         _StyleDefs(53)  =   "Named:id=31:Footing"
         _StyleDefs(54)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(55)  =   "Named:id=32:Selected"
         _StyleDefs(56)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(57)  =   "Named:id=33:Caption"
         _StyleDefs(58)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(59)  =   "Named:id=34:HighlightRow"
         _StyleDefs(60)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(61)  =   "Named:id=35:EvenRow"
         _StyleDefs(62)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(63)  =   "Named:id=36:OddRow"
         _StyleDefs(64)  =   ":id=36,.parent=29"
         _StyleDefs(65)  =   "Named:id=43:RecordSelector"
         _StyleDefs(66)  =   ":id=43,.parent=30"
         _StyleDefs(67)  =   "Named:id=46:FilterBar"
         _StyleDefs(68)  =   ":id=46,.parent=29"
      End
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      Begin VB.Label Label5 
         Caption         =   "%"
         Height          =   255
         Left            =   3960
         TabIndex        =   6
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "%"
         Height          =   255
         Left            =   3960
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblParticipatingSum 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   4
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lblBlockSum 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   255
         Left            =   2640
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Participating Interests = "
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   480
         Width           =   2415
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Block Interests = "
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2415
      End
   End
End
Attribute VB_Name = "frmPartner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 44
Option Explicit

Dim rs_Partner As ADODB.Recordset
Dim DataChanged As Boolean
Dim ThisModule As String



' Note : in this module, Partner = Interest
'        Partner is used logically, to match the
'           spec. tables
'        Interests is used for the user, to match
'           the Minor Well_Table figure


Public Sub Initialise()
    
  ' Update the sums
    SumBlockInterest
 
    'xCentre Me

End Sub


Private Sub DoBatchUpdate()
  
  On Error GoTo err_handler
  
  If DataChanged Then
    Screen.MousePointer = vbHourglass
    RWEB_Open
    Set rs_Partner.ActiveConnection = cnRweb
    rs_Partner.UpdateBatch
    Set rs_Partner.ActiveConnection = Nothing
    RWEB_Close
    Screen.MousePointer = vbDefault
    DataChanged = False
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
  Resume exit_sub

End Sub
Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
        
'   Function called by tdbgrid UnboundReadDataEx event
   
    Dim index As Long, bm As Variant
    
    On Error GoTo Error_Handler
        
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)

    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_Partner.AbsolutePosition = index
        Select Case Col
            Case 0
              GetUserData = rs_Partner![Partner]
            Case 1
              GetUserData = rs_Partner!Block_Interest
            Case 2
              GetUserData = rs_Partner!Participating_Interest
            Case Else
        End Select
    End If
    
exit_function:
    Exit Function
       
Error_Handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
  
End Function


Private Sub HandleEmptyGrid()
  
  On Error GoTo err_handler
  
' Handles the "empty grid = show add/edit form"
' design philosophy
   
  If (rs_Partner.RecordCount = 0) Then
    If bWriteOK And modMain.blnWriteWellMaint Then
      If (MsgBox("There are no interests. Add one?", vbYesNo, "No interests") = vbYes) Then
         btnAddPArtner.SetFocus
         SendKeys "~"
      Else
         btnOK.SetFocus
         SendKeys "~"
      End If
    Else
      MsgBox "There are no interests.", vbOKOnly
      btnOK_Click
    End If
  End If
    
exit_sub:
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".HandleEmptyGrid"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub

Private Sub SumBlockInterest()

    Dim sBM As Variant, SumBlockInterest As Double, SumParticipatingInterest As Double
  
    On Error GoTo err_handler
  
    SumBlockInterest = 0#
    SumParticipatingInterest = 0#

    If Not rs_Partner.EOF Then
        sBM = rs_Partner.Bookmark
        rs_Partner.MoveFirst
        Do Until rs_Partner.EOF
            SumBlockInterest = SumBlockInterest + rs_Partner.Fields("Block_Interest").value
            SumParticipatingInterest = SumParticipatingInterest + rs_Partner.Fields("Participating_Interest").value
            rs_Partner.MoveNext
        Loop
        
        rs_Partner.Bookmark = sBM
        
    End If
    
    lblBlockSum.Caption = SumBlockInterest
    
    If (SumBlockInterest <> 100#) Then
        ' Put percentage in red
        lblBlockSum.ForeColor = &HFF
    Else
        ' Put percentage in black
        lblBlockSum.ForeColor = &H0
    End If
    
    lblParticipatingSum.Caption = SumParticipatingInterest
    
    If (SumParticipatingInterest <> 100#) Then
        ' Put percentage in red
        lblParticipatingSum.ForeColor = &HFF
    Else
        ' Put percentage in black
        lblParticipatingSum.ForeColor = &H0
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".SumBlockInterest"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub



Private Sub ReceivePartnerInfo()
On Error GoTo err_handler


'Receive the current Partner information from the Add/Edit screen
With frmPartnerAddEdit
    DataChanged = False
    If .txtPartner.DataChanged Then
        rs_Partner.Fields("Partner").value = .sPartner
        DataChanged = True
    End If
    If .txtBlockInterest.DataChanged Then
        rs_Partner.Fields("Block_Interest").value = .fBlockInterest
        DataChanged = True
    End If
    If .txtParticipatingInterest.DataChanged Then
        rs_Partner.Fields("Participating_Interest").value = .fParticipatingInterest
        DataChanged = True
    End If
End With
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".ReceivePartnerInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub SendPartnerInfo()

  On Error GoTo err_handler

  ' Send the current Partner information to the Add/Edit screen
    
    frmPartnerAddEdit.sPartner = rs_Partner.Fields("Partner").value
    frmPartnerAddEdit.fBlockInterest = rs_Partner.Fields("Block_Interest").value
    frmPartnerAddEdit.fParticipatingInterest = rs_Partner.Fields("Participating_Interest").value

exit_sub:
  Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".SendPartnerInfo"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub btnAddPartner_Click()

    Dim iNewSequence As Long
    'Dim dummy As DAO.Recordset
    
    On Error GoTo err_handler
    
    Load frmPartnerAddEdit
    frmPartnerAddEdit.InitialiseAdd
    frmPartnerAddEdit.Show vbModal
    
    If frmPartnerAddEdit.Retval = ok Then
    
        rs_Partner.AddNew
        rs_Partner.Fields("WPAuto").value = CreateGUID
        
        ReceivePartnerInfo
        rs_Partner.Fields("HoleId").value = Current.Well.HoleID
      
        rs_Partner.Update
        DataChanged = True
        DoBatchUpdate
        
      ' On Error GoTo 0
             
        MaxRow = rs_Partner.RecordCount
        dbgPartners.ReBind
        rs_Partner.MoveLast
        dbgPartners.Bookmark = MakeBookmark(rs_Partner.AbsolutePosition)
        
      ' Update the sums
        SumBlockInterest
      
    End If
   
    Unload frmPartnerAddEdit
   
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnAddPartner_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
   
End Sub
Private Sub btnDelete_Click()

    Dim bm_next As Variant
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    rpos = IndexFromBookmark(dbgPartners.GetBookmark(0), 0)
    
    If rpos >= abs_Start Then

      If (MsgBox("Delete this interest?", vbYesNo + vbQuestion, "Partner Delete") = vbYes) Then
         rs_Partner.AbsolutePosition = rpos
      
         rs_Partner.Delete
         DataChanged = True
         DoBatchUpdate
         
         MaxRow = rs_Partner.RecordCount
         dbgPartners.ReBind
         
         If MaxRow < rpos And MaxRow > 0 Then
           dbgPartners.MoveLast
           dbgPartners.Bookmark = MakeBookmark(rs_Partner.AbsolutePosition)
         Else
           dbgPartners.ApproxCount = MaxRow
         End If
         
         If rs_Partner.RecordCount > 0 Then
         ' update the sums
           SumBlockInterest
           dbgPartners.Bookmark = MakeBookmark(rs_Partner.AbsolutePosition)
         Else
           HandleEmptyGrid
         End If
      End If
    
    End If
    
exit_sub:
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".btnDelete_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub



Private Sub btnEditPartner_Click()
    
    Dim dummy As Integer
    Dim sMsg As String
    Dim bm As Variant
    Dim rpos As Long
    
    On Error GoTo err_handler
    
    bm = dbgPartners.GetBookmark(0)
    rpos = IndexFromBookmark(bm, 0)
    If rpos >= abs_Start Then
    
      rs_Partner.AbsolutePosition = rpos
      bm = rs_Partner.Bookmark
      
    ' Passes the field values for the current record to PartnerAddEdit form
      Load frmPartnerAddEdit
      SendPartnerInfo
      frmPartnerAddEdit.InitialiseEdit
      frmPartnerAddEdit.Show vbModal
        
      If frmPartnerAddEdit.Retval = ok Then
          ' The return values have been validated, update the database
          ' rs_Partner.Edit
            ReceivePartnerInfo
            If DataChanged Then
              rs_Partner.Update
              DoBatchUpdate
              dbgPartners.ReBind
              rs_Partner.Bookmark = bm
              dbgPartners.Bookmark = MakeBookmark(rs_Partner.AbsolutePosition)
                   
            ' Update the sums
              SumBlockInterest
            End If
      End If
          
      Unload frmPartnerAddEdit
      
    End If

exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnEditPartner_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub


Private Sub btnOK_Click()

  On Error GoTo err_handler
 
  DoBatchUpdate
  Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
          
End Sub

Private Sub cmdExportToExcel_Click()
   Dim sExportFileName As String
   
   On Error GoTo err_handler
   
   sExportFileName = "Interests"
   Call ConvertGridToExcel(Me, dbgPartners, sLocalPath, sExportFileName)
   
exit_sub:
     Exit Sub
     
err_handler:
     LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click"
     Resume exit_sub
End Sub

Private Sub dbgPartners_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".dbgPartners_RowColChange"
  
  rpos = IndexFromBookmark(dbgPartners.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Partner.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnOK_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub dbgPartners_SelChange(Cancel As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(dbgPartners.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_Partner.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".dbgPartners_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub dbgPartners_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    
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
    dbgPartners.ApproxCount = MaxRow
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".dbgPartners_UnboundReadDataEx"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
    
End Sub

Private Sub Form_Activate()
    HandleEmptyGrid
End Sub

Private Sub Form_Load()
    
    Dim sSql As String
    
   FontFormControls Me
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".Form_Load"

'   set global variables required by tdbgrid for unbound extended mode
    MaxRow = 0
    MaxCol = 3
    
    
    
  ' Get all of the Partners for this well
    sSql = "SELECT WPAuto, HoleID, Partner, Block_Interest, Participating_Interest " _
      & " FROM Well_Partner_Table WHERE HoleID = " & SqlChar(Current.Well.HoleID) _
      & " ORDER BY Partner"
    RWEB_Open
    Set rs_Partner = New ADODB.Recordset
    rs_Partner.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    rs_Partner.Properties("Update Criteria") = adCriteriaKey
    Set rs_Partner.ActiveConnection = Nothing
    RWEB_Close
    
  ' Populate the recordset
  '  On Error Resume Next
  '  rs_Partner.MoveLast
  '  On Error GoTo err_handler
    
  ' setup tdbgrid
    MaxRow = rs_Partner.RecordCount
    MaxCol = 3
    dbgPartners.ReBind
    If MaxRow > 0 Then
      rs_Partner.MoveLast
      dbgPartners.Bookmark = MakeBookmark(rs_Partner.AbsolutePosition)
    End If
    
'   setup read-write access
    btnAddPArtner.Enabled = bWriteOK And modMain.blnWriteWellMaint
    btnEditPartner.Enabled = bWriteOK And modMain.blnWriteWellMaint
    btnDelete.Enabled = bWriteOK And modMain.blnWriteWellMaint
    
   If (Not bWriteOK) Or (Not modMain.blnWriteWellMaint) Then
      btnEditPartner.Enabled = True
      btnEditPartner.Caption = "View"
   End If
   
   DataChanged = False
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
  If Not rs_Partner Is Nothing Then
    rs_Partner.Close
    Set rs_Partner = Nothing
  End If
 
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
    Resume exit_sub
    
End Sub
