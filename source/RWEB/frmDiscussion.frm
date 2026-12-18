VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDiscussion 
   Caption         =   "Discussion"
   ClientHeight    =   8955
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10230
   Icon            =   "frmDiscussion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8955
   ScaleWidth      =   10230
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picGraphSplitter 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000C&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1665
      Left            =   2970
      ScaleHeight     =   1665
      ScaleWidth      =   195
      TabIndex        =   11
      Top             =   6060
      Width           =   195
   End
   Begin VB.PictureBox picModified 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      ScaleHeight     =   225
      ScaleWidth      =   10170
      TabIndex        =   4
      Top             =   8670
      Width           =   10230
      Begin VB.Label lblModified 
         Caption         =   "Modified"
         Height          =   195
         Left            =   4470
         TabIndex        =   8
         Top             =   0
         UseMnemonic     =   0   'False
         Width           =   2535
      End
      Begin VB.Label lblCreated 
         Caption         =   "Created"
         Height          =   195
         Left            =   900
         TabIndex        =   7
         Top             =   0
         UseMnemonic     =   0   'False
         Width           =   2535
      End
      Begin VB.Label lblModifiedLabel 
         Caption         =   "Modified:"
         Height          =   195
         Left            =   3630
         TabIndex        =   6
         Top             =   0
         Width           =   645
      End
      Begin VB.Label lblCreatedLabel 
         Caption         =   "Created:"
         Height          =   195
         Left            =   60
         TabIndex        =   5
         Top             =   0
         Width           =   645
      End
   End
   Begin VB.TextBox txtTitle 
      Height          =   315
      Left            =   3600
      MaxLength       =   100
      TabIndex        =   3
      Top             =   450
      Width           =   6525
   End
   Begin MSComctlLib.ListView lvwCategory 
      Height          =   7155
      Left            =   90
      TabIndex        =   1
      Top             =   780
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   12621
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.Toolbar tbrDiscuss 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10230
      _ExtentX        =   18045
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      TextAlignment   =   1
      _Version        =   393216
      BorderStyle     =   1
   End
   Begin RichTextLib.RichTextBox rtfDiscuss 
      Height          =   4035
      Left            =   2940
      TabIndex        =   9
      Top             =   840
      Width           =   7185
      _ExtentX        =   12674
      _ExtentY        =   7117
      _Version        =   393217
      BorderStyle     =   0
      HideSelection   =   0   'False
      ScrollBars      =   3
      RightMargin     =   0.5
      TextRTF         =   $"frmDiscussion.frx":000C
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   3090
      Top             =   5190
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":008E
            Key             =   "imgOpen"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":05D0
            Key             =   "imgSave"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":0B12
            Key             =   "imgCut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1054
            Key             =   "imgCopy"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1596
            Key             =   "imgPaste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1AD8
            Key             =   "imgBold"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1BEA
            Key             =   "imgItalic"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1CFC
            Key             =   "imgUnder"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDiscussion.frx":1E0E
            Key             =   "imgFont"
         EndProperty
      EndProperty
   End
   Begin VB.Image imgGraphSplitter 
      Height          =   1785
      Left            =   2940
      MousePointer    =   9  'Size W E
      Top             =   6000
      Width           =   255
   End
   Begin VB.Label lblCategory 
      Caption         =   "Category"
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   480
      Width           =   870
   End
   Begin VB.Label lblTitle 
      Caption         =   "Title"
      Height          =   195
      Left            =   2940
      TabIndex        =   2
      Top             =   480
      Width           =   630
   End
End
Attribute VB_Name = "frmDiscussion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const FORM_MIN_WIDTH = 10320
Private Const FORM_MIN_HEIGHT = 7950

Private m_rs As ADODB.Recordset
Private m_rsUser As ADODB.Recordset
Private m_NewItem As Boolean
Private m_CurrentItem As String
Private m_CurrentCat As String

Private bMoving As Boolean
Private m_Moving As Boolean
Private m_Position As Double
Private m_SplitMinLimit As Double
Private m_SplitMaxLimit As Double

Private m_LinkModule As LinkModuleConstants


Private Sub Form_Load()
Dim oButton As MSComctlLib.Button

   On Error GoTo err_handler
   
   Me.Icon = mdiGeois.Icon
   
   Me.Width = 15000
   Me.Height = 10900
   
   m_SplitMinLimit = 1500
   m_SplitMaxLimit = 6000
   
'   If (mdiGeois.ScaleWidth * 0.95) > FORM_MIN_WIDTH Then
'      Me.Width = mdiGeois.ScaleWidth * 0.95
'   Else
'      Me.Width = FORM_MIN_WIDTH
'   End If
'
'   If (mdiGeois.ScaleHeight * 1.1) > FORM_MIN_HEIGHT Then
'      Me.Height = mdiGeois.ScaleHeight * 1.1
'   Else
'      Me.Width = FORM_MIN_WIDTH
'   End If
   
   lvwCategory.Top = Me.ScaleTop + tbrDiscuss.Height + (Screen.TwipsPerPixelY * 4)
   lvwCategory.Left = Me.ScaleLeft + (Screen.TwipsPerPixelX * 4)
   
imgGraphSplitter.Visible = True 'False
imgGraphSplitter.ZOrder 0
'imgGraphSplitter.Move 100, 0, (Screen.TwipsPerPixelX * 5), picGraph.ScaleHeight
imgGraphSplitter.Move lvwCategory.Left + lvwCategory.Width, 0, (Screen.TwipsPerPixelX * 5), lvwCategory.Height  'picGraph.ScaleHeight
With imgGraphSplitter
   picGraphSplitter.Move .Left, .Top, .Width, .Height
End With
picGraphSplitter.ZOrder 0
picGraphSplitter.Visible = False
   
   lblCreated.Caption = ""
   lblModified.Caption = ""
   
   'Security
   txtTitle.Locked = Not bWriteOK
   txtTitle.Enabled = bWriteOK
   txtTitle.BackColor = IIf(bWriteOK, vbWindowBackground, vbButtonFace) ', EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
   
   rtfDiscuss.Locked = Not bWriteOK
   rtfDiscuss.Enabled = bWriteOK

   lvwCategory.View = lvwReport
   
   With tbrDiscuss
      .Buttons.Clear
      
      .ImageList = ImageList1
      
      Set oButton = .Buttons.Add(, "btnOpenFile", "", , "imgOpen")
      oButton.ToolTipText = "Open File"
      Set oButton = .Buttons.Add(, "btnSaveFile", "", , "imgSave")
      oButton.ToolTipText = "Save File"
      
      .Buttons.Add , , , tbrSeparator
      
      Set oButton = .Buttons.Add(, "btnCut", "", , "imgCut")
      oButton.ToolTipText = "Cut"
      Set oButton = .Buttons.Add(, "btnCopy", "", , "imgCopy")
      oButton.ToolTipText = "Copy"
      Set oButton = .Buttons.Add(, "btnPaste", "", , "imgPaste")
      oButton.ToolTipText = "Paste"
      
      '.Buttons.Add , "btnPrint"
      .Buttons.Add , , , tbrSeparator
      
      Set oButton = .Buttons.Add(, "btnFont", "", , "imgFont") ', "imgBold")
      oButton.ToolTipText = "Font"
      Set oButton = .Buttons.Add(, "btnBold", "", , "imgBold")
      oButton.ToolTipText = "Bold"
      Set oButton = .Buttons.Add(, "btnItalic", "", , "imgItalic")
      oButton.ToolTipText = "Italic"
      Set oButton = .Buttons.Add(, "btnUnder", "", , "imgUnder")
      oButton.ToolTipText = "Underline"
      
      .TextAlignment = tbrTextAlignBottom
   End With
   
   GetData
   
   If lvwCategory.ListItems.Count > 0 Then
      'lvwCategory.ListItems(1).Selected = True
      lvwCategory_ItemClick lvwCategory.SelectedItem
   End If
   
   If App.LogMode Then
      HookLimitSize Me.hwnd, FORM_MIN_WIDTH, FORM_MIN_HEIGHT
   End If
   
exit_sub:
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub
   
End Sub


Private Sub Form_Resize()
   On Error GoTo err_handler
   
   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If

   If Not App.LogMode Then
      If Me.Width < FORM_MIN_WIDTH Then
         Me.Width = FORM_MIN_WIDTH
      End If
      If Me.Height < FORM_MIN_HEIGHT Then
         Me.Height = FORM_MIN_HEIGHT
      End If
   End If
   
   PositionControls
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub Form_Unload(Cancel As Integer)
   ReleaseObject m_rs
   ReleaseObject m_rsUser

   'Stop intercepting messages
   Unhook
End Sub


Private Sub PositionControls()
   lvwCategory.Height = Me.ScaleHeight - picModified.Height - lvwCategory.Top - (Screen.TwipsPerPixelY * 3)
   
   lvwCategory.Width = imgGraphSplitter.Left - lvwCategory.Left
   
   imgGraphSplitter.Top = lvwCategory.Top
   imgGraphSplitter.Height = lvwCategory.Height
   
   rtfDiscuss.Left = imgGraphSplitter.Left + imgGraphSplitter.Width 'Me.ScaleHeight - picModified.Height - rtfDiscuss.Top - (Screen.TwipsPerPixelY * 3)
   
   rtfDiscuss.Height = Me.ScaleHeight - picModified.Height - rtfDiscuss.Top - (Screen.TwipsPerPixelY * 3)
   rtfDiscuss.Width = Me.ScaleWidth - rtfDiscuss.Left - (Screen.TwipsPerPixelX * 5)
   
   lblTitle.Left = rtfDiscuss.Left
   txtTitle.Left = lblTitle.Left + lblTitle.Width
   
End Sub


Private Sub imgGraphSplitter_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   With imgGraphSplitter
      picGraphSplitter.Move .Left, .Top, .Width, .Height
   End With
   picGraphSplitter.Visible = True
   picGraphSplitter.ZOrder 0
   m_Moving = True
End Sub


Private Sub imgGraphSplitter_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim sglPos As Double

   If m_Moving Then
      sglPos = X + imgGraphSplitter.Left
      If sglPos < m_SplitMinLimit Then
         picGraphSplitter.Left = m_SplitMinLimit
      ElseIf sglPos > m_SplitMaxLimit Then
         picGraphSplitter.Left = m_SplitMaxLimit
      Else
         picGraphSplitter.Left = sglPos
      End If
   End If
End Sub


Private Sub imgGraphSplitter_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   picGraphSplitter.Visible = False
   imgGraphSplitter.Left = picGraphSplitter.Left
   
   m_Moving = False
   'SizeControls imgSplitter.Top, picGraphSplitter.Left
   PositionControls
End Sub


Private Sub lvwCategory_ItemClick(ByVal Item As MSComctlLib.ListItem)
'Dim oRS As ADODB.Recordset

'Read my stuff
   If m_CurrentCat <> "" Then
      If txtTitle.DataChanged Or rtfDiscuss.DataChanged Then
         UpdateDiscussionItem
      End If
   End If
   
   m_rs.Filter = "DisTypeID=" & SqlChar(Item.Key)
   GetDiscussionItem Item.Key
   
   m_CurrentCat = Item.Key
End Sub

Private Sub rtfDiscuss_Change()
   rtfDiscuss.DataChanged = True
End Sub

Private Sub rtfDiscuss_Click()
    If rtfDiscuss.SelLength = 0 Then
        'cmbFonts(1).Text = rtfDrilling.SelFontName
        'cmbFontSize(1).Text = rtfDrilling.SelFontSize
        'Select Case rtfDrilling.SelColor
        'Case vbBlack
        '    cmbFontColour(1).ListIndex = 0
        'Case vbBlue
        '    cmbFontColour(1).ListIndex = 1
        'Case vbRed
        '    cmbFontColour(1).ListIndex = 2
        'Case vbGreen
        '    cmbFontColour(1).ListIndex = 3
        'End Select


    End If

End Sub


Private Sub rtfDiscuss_SelChange()
   tbrDiscuss.Buttons("btnBold").Value = IIf(rtfDiscuss.SelBold, tbrPressed, tbrUnpressed)
   tbrDiscuss.Buttons("btnItalic").Value = IIf(rtfDiscuss.SelItalic, tbrPressed, tbrUnpressed)
   tbrDiscuss.Buttons("btnUnder").Value = IIf(rtfDiscuss.SelUnderline, tbrPressed, tbrUnpressed)
   
'   If rtfDiscuss.SelBold Then
'   Else
'       tbrDiscuss.Buttons("btnBold").Value = tbrUnpressed
'   End If
'   If rtfDiscuss.SelItalic Then
'       tbrDiscuss.Buttons("btnItalic").Value = tbrPressed
'   Else
'       tbrDiscuss.Buttons("btnItalic").Value = tbrUnpressed
'   End If
'   If rtfDiscuss.SelUnderline Then
'       tbrDiscuss.Buttons("btnUnder").Value = tbrPressed
'   Else
'       tbrDiscuss.Buttons("btnUnder").Value = tbrUnpressed
'   End If

End Sub

Private Sub tbrDiscuss_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim strOpen As String
Dim lErrNo As Long

Static bInHere As Boolean

   On Error GoTo err_handler
    
   If bInHere Then Exit Sub
   bInHere = True
   
   DoEvents
   
    
   Select Case Button.Key
      Case "btnOpenFile"
        ' Declare a string variable to hold the file name.
        ' Then invoke the ShowOpen method to show
        ' the dialog box. Set the variable to the Filename
        ' property. Finally, load the RichTextBox control.
        
        mdiGeois.CommonDialog1.FileName = ""
        'mdiGeois.CommonDialog1.Filter = "*.rtf"
        'mdiGeois.CommonDialog1.Filter = "All Files (*.*)|*.*|Rich Text Format (*.rtf)|*.rtf|Text (*.txt)|*.txt"
        mdiGeois.CommonDialog1.Filter = "Rich Text Format (*.rtf)|*.rtf|Text (*.txt)|*.txt"
        mdiGeois.CommonDialog1.FilterIndex = 1

        
        mdiGeois.CommonDialog1.ShowOpen
        strOpen = mdiGeois.CommonDialog1.FileName
        
        On Error Resume Next
        If mdiGeois.CommonDialog1.FilterIndex = 1 Then
            rtfDiscuss.LoadFile strOpen, rtfRTF
        Else
            rtfDiscuss.LoadFile strOpen, rtfText
        End If
         
         lErrNo = Err.Number
         If lErrNo <> 0 Then
            If lErrNo = 321 Then
               MsgBox Err.Description, vbExclamation + vbOKOnly, "Open File"
            Else
               'Pass the error though
               On Error GoTo err_handler
               Err.Raise lErrNo
            End If
         End If
         
    Case "btnSaveFile"
        mdiGeois.CommonDialog1.ShowSave
        rtfDiscuss.SaveFile mdiGeois.CommonDialog1.FileName, rtfRTF
        
    Case "btnCut"
        Clipboard.Clear
        Clipboard.SetText rtfDiscuss.SelText 'Screen.ActiveControl.SelText
        rtfDiscuss.SelText = ""
        
    Case "btnCopy"
        Clipboard.Clear
        Clipboard.SetText rtfDiscuss.SelText 'Screen.ActiveControl.SelText
    
    Case "btnPaste"
        'Screen.ActiveControl.SelText = Clipboard.GetText()
        rtfDiscuss.SelText = Clipboard.GetText()
    
'    Case "btnPrint"
'        mdiGeois.CommonDialog1.Flags = cdlPDReturnDC + cdlPDNoPageNums
'
'        If rtfDiscuss.SelLength = 0 Then
'            dlgCommon.Flags = dlgCommon.Flags + cdlPDAllPages
'        Else
'            dlgCommon.Flags = dlgCommon.Flags + cdlPDSelection
'        End If
'        mdiGeois.CommonDialog1.ShowPrinter
'        Printer.Print ""
'        rtfDiscuss.SelPrint mdiGeois.CommonDialog1.hDC
    
    Case "btnBold"
        If rtfDiscuss.SelBold = False Then
            rtfDiscuss.SelBold = True
        Else
            rtfDiscuss.SelBold = False
        End If
    
    Case "btnItalic"
        If rtfDiscuss.SelItalic = False Then
            rtfDiscuss.SelItalic = True   'rtfGeoSummary.SetFocus
        Else
            rtfDiscuss.SelItalic = False  'rtfGeoSummary.SetFocus
        End If
        
    Case "btnUnder"
        If rtfDiscuss.SelUnderline = False Then
            rtfDiscuss.SelUnderline = True
        Else
            rtfDiscuss.SelUnderline = False
        End If
    
    Case "btnFont"
      'On Error Resume Next
      
      mdiGeois.CommonDialog1.Flags = cdlCFBoth Or cdlCFEffects 'cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
      
      mdiGeois.CommonDialog1.FontName = rtfDiscuss.SelFontName
      mdiGeois.CommonDialog1.FontSize = rtfDiscuss.SelFontSize
      mdiGeois.CommonDialog1.FontStrikethru = IIf(IsNull(rtfDiscuss.SelStrikeThru), False, rtfDiscuss.SelStrikeThru)
      mdiGeois.CommonDialog1.FontUnderline = IIf(IsNull(rtfDiscuss.SelUnderline), False, rtfDiscuss.SelUnderline)
      mdiGeois.CommonDialog1.FontBold = IIf(IsNull(rtfDiscuss.SelBold), False, rtfDiscuss.SelBold)
      mdiGeois.CommonDialog1.FontItalic = IIf(IsNull(rtfDiscuss.SelItalic), False, rtfDiscuss.SelItalic)
      mdiGeois.CommonDialog1.Color = IIf(IsNull(rtfDiscuss.SelColor), vbBlack, rtfDiscuss.SelColor)
      
      mdiGeois.CommonDialog1.ShowFont
      
      rtfDiscuss.SelFontName = mdiGeois.CommonDialog1.FontName
      rtfDiscuss.SelFontSize = mdiGeois.CommonDialog1.FontSize
      rtfDiscuss.SelStrikeThru = mdiGeois.CommonDialog1.FontStrikethru
      rtfDiscuss.SelUnderline = mdiGeois.CommonDialog1.FontUnderline
      rtfDiscuss.SelBold = mdiGeois.CommonDialog1.FontBold
      rtfDiscuss.SelItalic = mdiGeois.CommonDialog1.FontItalic
      rtfDiscuss.SelColor = mdiGeois.CommonDialog1.Color
        
      Call rtfDiscuss_SelChange
      
    End Select
    
        
exit_sub:
   bInHere = False
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".tbrDiscuss_ButtonClick()"
   Resume exit_sub
Resume
End Sub


Private Sub GetData()
Dim sSQL As String

   On Error GoTo err_handler
   
   sSQL = "SELECT Sec_User,sec_UserName "
   sSQL = sSQL & " FROM tblSecurity_User "
   
   Set m_rsUser = New ADODB.Recordset
   RWEB_Open
   m_rsUser.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
   Set m_rsUser.ActiveConnection = Nothing
   RWEB_Close
   
   
   lvwCategory.ListItems.Clear
   lvwCategory.ColumnHeaders.Add , , "Category", lvwCategory.Width - 250
   lvwCategory.HideColumnHeaders = True
   
   sSQL = "SELECT DisTypeID,DisName,DisDesc,MapSection,SystemLocked "
   sSQL = sSQL & " FROM LU_Discuss "
   sSQL = sSQL & " ORDER BY DisName"
   
   Set m_rs = New ADODB.Recordset
   RWEB_Open
   m_rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
   Set m_rs.ActiveConnection = Nothing
   RWEB_Close
   
   Do While Not m_rs.EOF
      lvwCategory.ListItems.Add , m_rs.Fields("DisTypeID").Value, m_rs.Fields("DisName").Value
      If m_LinkModule <> None Then
         If (Not IsNull(m_rs.Fields("MapSection").Value)) And (Not IsNull(m_rs.Fields("SystemLocked").Value)) Then
            If m_LinkModule = m_rs.Fields("MapSection").Value Then
               If m_rs.Fields("SystemLocked").Value <> 0 Then
                  'lvwCategory.SelectedItem = m_rs.Fields("DisTypeID").Value
                  lvwCategory.ListItems(m_rs.Fields("DisTypeID").Value).Selected = True
               End If
            End If
         End If
      End If
      m_rs.MoveNext
   Loop
   
exit_sub:
   RWEB_Close
   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetData()"
    Resume exit_sub
   
End Sub


Private Sub GetDiscussionItem(ByVal szItem)
Dim sSQL As String
Dim ors As ADODB.Recordset
Dim szUserName As String
Dim oButton As MSComctlLib.Button

   On Error GoTo err_handler
   
   sSQL = "SELECT *"
   sSQL = sSQL & " FROM Discuss "
   sSQL = sSQL & " WHERE DisTypeID=" & SqlChar(szItem)
   sSQL = sSQL & " AND HoleID = " & SqlChar(HoleId)
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If Not ors.EOF Then
      m_CurrentItem = ors.Fields("DiscussID").Value
      txtTitle.Text = ors.Fields("DisTitle").Value
      rtfDiscuss.TextRTF = ors.Fields("DiscussTxt").Value
      
      szUserName = GetUserName(ors.Fields("CreatedByID").Value)
      If szUserName <> "" Then
         szUserName = szUserName & " on "
      End If
      lblCreated.Caption = szUserName & Format$(ors.Fields("DateCreated").Value, "dd-Mmm-yyyy Hh:nn")
      lblCreatedLabel.Visible = True
      lblCreated.Visible = True
      
      If IsNull(ors.Fields("DateEdited").Value) Then
         lblModifiedLabel.Visible = False
         lblModified.Visible = False
      Else
         szUserName = GetUserName(ors.Fields("EditedByID").Value)
         If szUserName <> "" Then
            szUserName = szUserName & " on "
         End If
         lblModified.Caption = szUserName & Format$(ors.Fields("DateEdited").Value, "dd-Mmm-yyyy Hh:nn")
         lblModifiedLabel.Visible = True
         lblModified.Visible = True
      End If
      m_NewItem = False
   
      'Security
      If (Sec_Level <> Ops_User) Then
         If bWriteOK Then
            txtTitle.Locked = Not bWriteOK
            txtTitle.Enabled = bWriteOK
            txtTitle.BackColor = IIf(bWriteOK, vbWindowBackground, vbButtonFace)
            rtfDiscuss.Locked = Not bWriteOK
            rtfDiscuss.Enabled = bWriteOK
            
            For Each oButton In tbrDiscuss.Buttons
               oButton.Enabled = bWriteOK
            Next
         End If
      End If
   Else
      txtTitle.Text = m_rs.Fields("DisDesc").Value
      rtfDiscuss.Text = ""
      lblCreatedLabel.Visible = False
      lblCreated.Visible = False
      lblModifiedLabel.Visible = False
      lblModified.Visible = False
      
      m_NewItem = True
      
      If (Sec_Level <> Ops_User) Then 'Or (Not bWriteOK) Then
         txtTitle.Locked = True
         txtTitle.Enabled = False
         txtTitle.BackColor = vbButtonFace
         rtfDiscuss.Locked = True
         rtfDiscuss.Enabled = False
      
         For Each oButton In tbrDiscuss.Buttons
            oButton.Enabled = False
         Next
         
      End If

   End If
   
   rtfDiscuss.DataChanged = False
   txtTitle.DataChanged = False
   
      
exit_sub:
   ReleaseObject oButton
   ReleaseObject ors
   RWEB_Close
   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetData()"
    Resume exit_sub
Resume
End Sub


Private Sub UpdateDiscussionItem()
Dim sSQL As String
Dim ors As ADODB.Recordset
Dim szItemID As String
Dim bChanged As Boolean

   On Error GoTo err_handler
   
   If m_NewItem Then
      szItemID = CreateGUID
'      sSQL = "INSERT INTO Discuss (DiscussID,DisTypeID,HoleID,DisTitle,DateCreated,CreatedByID)" ',DiscussTxt ) "
'      sSQL = sSQL & " VALUES ("
'      sSQL = sSQL & SqlChar(szItemID)
'      sSQL = sSQL & "," & SqlChar(m_CurrentCat)
'      sSQL = sSQL & "," & SqlChar(HoleId)
'      sSQL = sSQL & "," & SqlChar(txtTitle.Text)
'      sSQL = sSQL & ",GETDATE()"
'      sSQL = sSQL & "," & SqlChar(gUserID)
'      'sSQL = sSQL & "," & SqlChar(rtfDiscuss.Text)
'      sSQL = sSQL & ")"
'
'      RWEB_Open
'      'cnRweb.Execute sSQL
      
      sSQL = "SELECT * FROM Discuss"
      sSQL = sSQL & " WHERE DiscussID=" & SqlChar(szItemID)
      RWEB_Open
      'cnRweb.Execute sSQL
      Set ors = New ADODB.Recordset
      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
   
      ors.AddNew
      ors.Fields("DiscussID").Value = szItemID
      ors.Fields("DisTypeID").Value = m_CurrentCat
      ors.Fields("HoleID").Value = HoleId
      ors.Fields("DisTitle").Value = txtTitle.Text
      ors.Fields("DateCreated").Value = Now()
      ors.Fields("CreatedByID").Value = gUserID

      ors.Fields("DiscussTxt").AppendChunk rtfDiscuss
      ors.Update
      
      RWEB_Open
      Set ors.ActiveConnection = cnRweb
      ors.UpdateBatch
      RWEB_Close
   
   Else
'        If Len(rtfDrilling.Text) > 0 Then
'            If Not IsNull(rs_WDS.Fields("Drilling_Summary")) Then
'                If rs_WDS.Fields("Drilling_Summary").Value <> rtfDrilling.TextRTF Then
'                    rs_WDS.Fields("Drilling_Summary").AppendChunk rtfDrilling
'                End If
'            Else
'                rs_WDS.Fields("Drilling_Summary").AppendChunk rtfDrilling
'            End If
'        Else
'            If Not IsNull(rs_WDS.Fields("Drilling_Summary")) Then
'                rs_WDS.Fields("Drilling_Summary") = Null
'            End If
'        End If
      sSQL = "SELECT * FROM Discuss"
      sSQL = sSQL & " WHERE DiscussID=" & SqlChar(m_CurrentItem)
      RWEB_Open
      Set ors = New ADODB.Recordset
      ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
   
      bChanged = False
      
      If txtTitle.DataChanged Then
         If ors.Fields("DisTitle").Value <> txtTitle.Text Then
            ors.Fields("DisTitle").Value = txtTitle.Text
            bChanged = True
         End If
      End If
      
      If rtfDiscuss.DataChanged Then
         If Not IsNull(ors.Fields("DiscussTxt").Value) Then
            If ors.Fields("DiscussTxt").Value <> rtfDiscuss.TextRTF Then
               ors.Fields("DiscussTxt").AppendChunk rtfDiscuss
               bChanged = True
            End If
         Else
            ors.Fields("DiscussTxt").AppendChunk rtfDiscuss
            bChanged = True
         End If
      End If
      
      If bChanged Then
         ors.Fields("DateEdited").Value = Now()
         ors.Fields("EditedByID").Value = gUserID
         ors.Update
      
         RWEB_Open
         Set ors.ActiveConnection = cnRweb
         ors.UpdateBatch
         RWEB_Close
      End If
   
   End If

exit_sub:
   ReleaseObject ors
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".UpdateDiscussionItem()"
   Resume exit_sub
End Sub


Private Function GetUserName(ByVal UserID As String) As String
   m_rsUser.Filter = "Sec_User=" & SqlChar(UserID)
   If Not m_rsUser.EOF Then
      If Not IsNull(m_rsUser.Fields("Sec_UserName").Value) Then
         GetUserName = Trim$(m_rsUser.Fields("Sec_UserName").Value)
      End If
   End If
End Function


Public Property Get LinkModule() As LinkModuleConstants
   LinkModule = m_LinkModule
End Property
Public Property Let LinkModule(ByVal vNewValue As LinkModuleConstants)
   m_LinkModule = vNewValue
End Property

