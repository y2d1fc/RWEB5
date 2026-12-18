VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   Caption         =   "REX Test"
   ClientHeight    =   8100
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11385
   LinkTopic       =   "Form1"
   ScaleHeight     =   8100
   ScaleWidth      =   11385
   StartUpPosition =   2  'CenterScreen
   Begin RichTextLib.RichTextBox txtMessage2 
      Height          =   3405
      Left            =   4200
      TabIndex        =   11
      Top             =   3780
      Width           =   3825
      _ExtentX        =   6747
      _ExtentY        =   6006
      _Version        =   393217
      ScrollBars      =   2
      TextRTF         =   $"frmMain.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin RichTextLib.RichTextBox txtMessage 
      Height          =   3255
      Left            =   60
      TabIndex        =   10
      Top             =   3750
      Width           =   3645
      _ExtentX        =   6429
      _ExtentY        =   5741
      _Version        =   393217
      ScrollBars      =   2
      TextRTF         =   $"frmMain.frx":007B
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CheckBox chkSyncScroll 
      Caption         =   "Synchronize Scrolling"
      Height          =   255
      Left            =   5250
      TabIndex        =   9
      Top             =   7380
      Width           =   1995
   End
   Begin MSComctlLib.ProgressBar prgMain 
      Height          =   255
      Left            =   60
      TabIndex        =   8
      Top             =   7800
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   3870
      TabIndex        =   7
      Top             =   7350
      Width           =   1185
   End
   Begin VB.CommandButton cmdUncheckAll 
      Caption         =   "Uncheck All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2610
      TabIndex        =   6
      Top             =   7350
      Width           =   1185
   End
   Begin VB.CommandButton cmdCheckAll 
      Caption         =   "Check All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1350
      TabIndex        =   5
      Top             =   7350
      Width           =   1185
   End
   Begin VB.CommandButton cmdFolder 
      Caption         =   "&Folder..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   90
      TabIndex        =   3
      Top             =   7350
      Width           =   1185
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   10200
      TabIndex        =   2
      Top             =   7350
      Width           =   1185
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Run &Test"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8970
      TabIndex        =   1
      Top             =   7350
      Width           =   1185
   End
   Begin MSComctlLib.StatusBar stbMain 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   7725
      Width           =   11385
      _ExtentX        =   20082
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Bevel           =   0
            Object.Width           =   19579
            Object.ToolTipText     =   "Selected folder"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwTemplate 
      Height          =   3615
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   11265
      _ExtentX        =   19870
      _ExtentY        =   6376
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Type TestResult
    IsSelectPassed As Boolean
    IsFromPassed As Boolean
    IsWherePassed As Boolean
    IsOrderPassed As Boolean
End Type

Private objTemplateManager As PDSIQry.TemplateManagerInterface
Private objQry As PDSIQry.QueryExport
Private strFolder As String

Private WithEvents objTextBoxHelper As TextBoxHelper
Attribute objTextBoxHelper.VB_VarHelpID = -1

Public Property Let QueryExport(ByRef Value As QueryExport)
    Set objQry = Value
End Property

Private Sub cmdCheckAll_Click()
    
    Dim i As Integer
    For i = 1 To lvwTemplate.ListItems.Count
        lvwTemplate.ListItems(i).Checked = True
    Next i
    
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdFolder_Click()
        
    Dim frm As frmDlgFolder
    Set frm = New frmDlgFolder
    With frm
        .Init Left$(App.Path, 2), strFolder
        .Show vbModal, Me
        If Not .IsCancel Then
            strFolder = .SelectedFolder
            PopulateListView
        End If
    End With
    Unload frm
    Set frm = Nothing
    
End Sub

Private Sub cmdRefresh_Click()
    
    PopulateListView
    
End Sub

Private Sub cmdRun_Click()
            
    On Error GoTo ErrorHandler
    
    'PopulateListView
    txtMessage.Text = ""
    txtMessage2.Text = ""
    
    If lvwTemplate.ListItems.Count = 0 Then
        MsgBox "There is no template to test.", vbExclamation, App.ProductName
        Exit Sub
    End If
            
    'create objects
    Dim objDataLoader As PDSIQry.DataLoader
    Set objDataLoader = objQry.GetDataLoader
    Dim objParser As MSXML2.DOMDocument30
    Set objParser = New MSXML2.DOMDocument30
    
    'set progress bar
    prgMain.Min = 0
    prgMain.Max = lvwTemplate.ListItems.Count
    prgMain.Value = 0
    prgMain.Visible = True
        
    'iterate through item of listview and do testing
    Dim i As Integer, intMax As Integer
    intMax = lvwTemplate.ListItems.Count
    Dim objView As PDSIQry.View, objTemplate As PDSIQry.Template
    Dim typNewSQL As PDSIQry.SQL, objItem As ListItem, typTestResult As TestResult
    For i = 1 To intMax
        Set objItem = lvwTemplate.ListItems(i)
        If objItem.Checked Then
            'get SQL from existing template
            objItem.ListSubItems(4).Text = "Checking..."
            If Dir(objItem.Key) <> "" Then
                Set objTemplate = objTemplateManager.ImportTemplateFromFile(objItem.Key, , False)
                objParser.Load objItem.Key
                Set objView = objTemplateManager.LoadView(objTemplate, objParser.xml)
                
                'build new SQL using current version of REX
                With typNewSQL
                    If objView.GetViewFields.Count > 0 Then
                        .Select = objDataLoader.MakeSQLSelect(objView, 0)
                    Else
                        .Select = ""
                    End If
                    .From = objDataLoader.MakeSQLFrom(objView)
                    .Where = objDataLoader.MakeSQLWhere(objView)
                    .Order = objDataLoader.MakeSQLOrder(objView)
                End With
                        
                'show test result
                typTestResult = IsTestPassed(objView.SQL, typNewSQL)
                If typTestResult.IsSelectPassed _
                    And typTestResult.IsFromPassed _
                    And typTestResult.IsWherePassed _
                    And typTestResult.IsOrderPassed Then
                    
                    objItem.ListSubItems(4).Text = "Passed"
                    SetListItemColor objItem, COLOR_PASSED
                Else
                    objItem.ListSubItems(4).Text = "Failed"
                    SetListItemColor objItem, COLOR_FAILED
                    DisplayError objItem, typTestResult, objView.SQL, typNewSQL
                End If
                
                objView.Terminate
            Else
                objItem.ListSubItems(4).Text = "File has been renamed or deleted."
                SetListItemColor objItem, vbWindowText
            End If
        Else
            objItem.ListSubItems(4).Text = "Skipped"
            SetListItemColor objItem, vbWindowText
        End If
        lvwTemplate.Refresh
        prgMain.Value = i
    Next i
    
    prgMain.Visible = False
    lvwTemplate.Refresh
    
    'clean up
    Set objDataLoader = Nothing
    Set objView = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Dim intResponse As VbMsgBoxResult
    intResponse = MsgBox(Err.Description, vbExclamation + vbAbortRetryIgnore, App.ProductName)
    If intResponse = vbRetry Then
        Resume
    ElseIf intResponse = vbIgnore Then
        If Not objItem Is Nothing Then
            objItem.ListSubItems(4).Text = "#Error#"
        End If
        Resume Next
    Else
        prgMain.Visible = False
        lvwTemplate.Refresh
    End If

    
End Sub

Private Function IsTestPassed(ByRef OldSQL As PDSIQry.SQL, ByRef NewSQL As PDSIQry.SQL) As TestResult
    
    Dim typ As TestResult
    With typ
        .IsSelectPassed = (Trim$(UCase$(OldSQL.Select)) = Trim$(UCase$(NewSQL.Select)))
        .IsFromPassed = (Trim$(UCase$(OldSQL.From)) = Trim$(UCase$(NewSQL.From)))
        .IsWherePassed = True ' (Trim$(UCase$(OldSQL.Where)) = Trim$(UCase$(NewSQL.Where)))
        .IsOrderPassed = (Trim$(UCase$(OldSQL.Order)) = Trim$(UCase$(NewSQL.Order)))
    End With
    IsTestPassed = typ
    
End Function

Private Sub DisplayError(ByRef Item As ListItem, ByRef TestResult As TestResult, ByRef OldSQL As PDSIQry.SQL, ByRef NewSQL As PDSIQry.SQL)
        
    Dim strMsg As String
    strMsg = "TEMPLATE " & vbTab & ": " & Item.ListSubItems(1).Text & vbCrLf & _
            "FILE NAME " & vbTab & ": " & Item.Key & vbCrLf
    DisplayText txtMessage, strMsg, vbWindowText
    DisplayText txtMessage2, strMsg, vbWindowText
    
    If Not TestResult.IsSelectPassed Then
        DisplayMessage OldSQL.Select, NewSQL.Select
    End If
    If Not TestResult.IsFromPassed Then
        DisplayMessage OldSQL.From, NewSQL.From
    End If
    If Not TestResult.IsWherePassed Then
        DisplayMessage OldSQL.Where, NewSQL.Where
    End If
    If Not TestResult.IsOrderPassed Then
        DisplayMessage OldSQL.Order, NewSQL.Order
    End If
    strMsg = "<END OF REPORT FOR TEMPLATE " & Item.ListSubItems(1).Text & ">" & vbCrLf & vbCrLf
    DisplayText txtMessage, strMsg, vbWindowText
    DisplayText txtMessage2, strMsg, vbWindowText
        
End Sub

Private Sub DisplayMessage(ByRef Message1 As String, ByRef Message2 As String)
            
    Dim strMessage1() As String
    strMessage1 = Split(Message1, " ")
    Dim strMessage2() As String
    strMessage2 = Split(Message2, " ")
    Dim intMax1 As Integer
    intMax1 = UBound(strMessage1)
    Dim intMax2 As Integer
    intMax2 = UBound(strMessage2)
        
    Dim blnKeepGoing As Boolean, i As Integer
    blnKeepGoing = True
    While blnKeepGoing
        If UCase$(Trim$(strMessage1(i))) = UCase$(Trim$(strMessage2(i))) Then
            DisplayText txtMessage, strMessage1(i) & " ", vbWindowText
            DisplayText txtMessage2, strMessage2(i) & " ", vbWindowText
        Else
            DisplayText txtMessage, strMessage1(i) & " ", vbRed
            DisplayText txtMessage2, strMessage2(i) & " ", vbRed
        End If
        i = i + 1
        If i > intMax1 Or i > intMax2 Then
            blnKeepGoing = False
        End If
    Wend
    
    If i <= intMax1 Then
        Dim j As Integer
        For j = i To intMax1
            DisplayText txtMessage, strMessage1(j) & " ", vbRed
        Next j
    End If
    If i <= intMax2 Then
        For j = i To intMax2
            DisplayText txtMessage2, strMessage2(j) & " ", vbRed
        Next j
    End If
    
    DisplayText txtMessage, vbCrLf, vbWindowText
    DisplayText txtMessage2, vbCrLf, vbWindowText
        
End Sub

Private Sub cmdUncheckAll_Click()
    
    Dim i As Integer
    For i = 1 To lvwTemplate.ListItems.Count
        lvwTemplate.ListItems(i).Checked = False
    Next i
    
End Sub

Private Sub Form_Load()
            
    Set objTemplateManager = objQry.GetTemplateManager()
    Set objTextBoxHelper = New TextBoxHelper
    objTextBoxHelper.Init txtMessage
    strFolder = App.Path
    MakeListViewColumns
    PopulateListView
    cmdFolder.ToolTipText = "Current folder: " & strFolder
        
End Sub

Private Sub MakeListViewColumns()
         
    With lvwTemplate
        .ColumnHeaders.Add , , "File Name", 3000
        .ColumnHeaders.Add , , "Template Name", 2000
        .ColumnHeaders.Add , , "Template Type", 1600
        .ColumnHeaders.Add , , "Description", 2500
        .ColumnHeaders.Add , , "Test Status", 1000
    End With
    
End Sub

Private Sub PopulateListView()
    
    lvwTemplate.ListItems.Clear
    
    Dim strFileNames() As String
    strFileNames = FileHelper.GetFileNames(strFolder, "*.XML")
    If strFileNames(0) = "" Then
        Exit Sub
    End If
    
    Dim i As Integer, intMax As Integer, objTemplate As PDSIQry.Template, objItem As ListItem
    intMax = UBound(strFileNames)
    For i = 0 To intMax
        On Error Resume Next
        Set objTemplate = objTemplateManager.ImportTemplateFromFile(strFileNames(i), , False)
        If Err.Number = 0 Then
            With objTemplate
                AddListViewItem strFileNames(i), .CustomName, .TemplateType, .Description, "", vbWindowText
            End With
        Else
            'AddListViewItem strFileNames(i), Err.Description, Err.Description, Err.Description, "Error", vbGrayText
            Err.Clear
        End If
        On Error GoTo 0
    Next i
    
    Set objTemplate = Nothing
    
End Sub

Private Sub AddListViewItem(ByVal FileName As String, ByVal CustomName As String, ByVal TemplateType As String, ByVal Description As String, ByVal Tag As String, ByVal ForeColor As Long)
    
    Dim objItem As ListItem, objSubItem As ListSubItem
    With lvwTemplate
        Set objItem = .ListItems.Add(, FileName, FileHelper.StripOutPath(FileName))
        Set objSubItem = objItem.ListSubItems.Add(, , CustomName)
        Set objSubItem = objItem.ListSubItems.Add(, , TemplateType)
        Set objSubItem = objItem.ListSubItems.Add(, , Description)
        Set objSubItem = objItem.ListSubItems.Add(, , "         ")
    End With
    With objItem
        .ToolTipText = FileName
        .Tag = Tag
        .Checked = True
    End With
    SetListItemColor objItem, ForeColor
    
End Sub

Private Sub SetListItemColor(ByRef Item As ListItem, ByVal ForeColor As Long)
    
    Dim i As Integer
    With Item
        .ForeColor = ForeColor
        For i = 1 To .ListSubItems.Count
            .ListSubItems(i).ForeColor = ForeColor
        Next i
    End With
    
End Sub

Private Sub Form_Resize()
    
    If WindowState = vbMinimized Then
        Exit Sub
    End If
    
    lvwTemplate.Move 0, 0, ScaleWidth, (ScaleHeight - 800) \ 2
    txtMessage.Move 0, lvwTemplate.Height + 50, (ScaleWidth - 100) \ 2, (ScaleHeight - 800) \ 2
    txtMessage2.Move txtMessage.Width + 50, lvwTemplate.Height + 50, (ScaleWidth - 100) \ 2, (ScaleHeight - 800) \ 2
    cmdFolder.Move 0, lvwTemplate.Height + 50 + txtMessage.Height + 150
    cmdCheckAll.Move cmdFolder.Width + 50, lvwTemplate.Height + 50 + txtMessage.Height + 150
    cmdUncheckAll.Move cmdFolder.Width + cmdCheckAll.Width + 100, lvwTemplate.Height + 50 + txtMessage.Height + 150
    cmdRefresh.Move cmdFolder.Width + cmdCheckAll.Width + cmdUncheckAll.Width + 150, lvwTemplate.Height + 50 + txtMessage.Height + 150
    cmdRun.Move ScaleWidth - cmdRun.Width * 2 - 250, lvwTemplate.Height + 50 + txtMessage.Height + 150
    cmdClose.Move ScaleWidth - cmdRun.Width - 200, lvwTemplate.Height + 50 + txtMessage.Height + 150
    prgMain.Move 0, ScaleHeight - prgMain.Height, ScaleWidth, prgMain.Height
    chkSyncScroll.Move txtMessage2.Left, txtMessage2.Top + txtMessage2.Height + 100
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set objTextBoxHelper = Nothing
End Sub

Private Sub lvwTemplate_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    
    If Item.Tag = "Error" Then
        MsgBox "You could not test an invalid template.", vbExclamation, App.ProductName
        Item.Checked = False
    End If
    
End Sub

Private Sub objTextBoxHelper_VerticalScroll(ByVal ScrollRequest As Long)
    If chkSyncScroll.Value = vbChecked Then
        SendMessage txtMessage2.hwnd, WM_VSCROLL, ScrollRequest, 0
    End If
End Sub

Public Sub DisplayText(ByRef Display As RichTextBox, ByRef Text As String, ByVal Color As Long)

    With Display
        .SelStart = Len(.Text)
        .SelColor = Color
        .SelText = Text
    End With
    
End Sub
