VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Dialog 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "WellCAD Log Generator"
   ClientHeight    =   8880
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   12585
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Dialog.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8880
   ScaleWidth      =   12585
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame8 
      Caption         =   " Alias Path "
      Height          =   1035
      Left            =   3900
      TabIndex        =   41
      Top             =   5730
      Width           =   8595
      Begin VB.CommandButton cmdBrowseAliasFile 
         Caption         =   "..."
         Height          =   315
         Left            =   8130
         TabIndex        =   43
         Top             =   360
         Width           =   315
      End
      Begin VB.TextBox txtAliasFilePath 
         Height          =   315
         Left            =   165
         TabIndex        =   42
         Top             =   375
         Width           =   7905
      End
   End
   Begin VB.Frame Frame7 
      Caption         =   "  "
      Height          =   1035
      Left            =   3900
      TabIndex        =   39
      Top             =   6960
      Width           =   8595
      Begin VB.CheckBox chkImportAscii 
         Caption         =   "Import ASCII/&Text File"
         Height          =   195
         Left            =   150
         TabIndex        =   14
         Top             =   0
         Width           =   1935
      End
      Begin VB.TextBox txtAsciiFilePath 
         Height          =   315
         Left            =   150
         TabIndex        =   15
         Top             =   360
         Width           =   7905
      End
      Begin VB.CommandButton cmbBrowseAscii 
         Caption         =   "..."
         Height          =   315
         Left            =   8130
         TabIndex        =   16
         Top             =   360
         Width           =   315
      End
   End
   Begin VB.Frame Frame6 
      Height          =   1935
      Left            =   3900
      TabIndex        =   38
      Top             =   1020
      Width           =   8595
      Begin VB.CommandButton cmdBrowseLogDoc 
         Caption         =   "..."
         Height          =   315
         Left            =   8130
         TabIndex        =   6
         Top             =   1380
         Width           =   315
      End
      Begin VB.TextBox txtLogDoc 
         Height          =   315
         Left            =   450
         TabIndex        =   5
         Top             =   1380
         Width           =   7605
      End
      Begin VB.CommandButton cmdBrowseTemplate 
         Caption         =   "..."
         Height          =   315
         Left            =   8130
         TabIndex        =   3
         Top             =   570
         Width           =   315
      End
      Begin VB.TextBox txtTemplate 
         Height          =   315
         Left            =   450
         TabIndex        =   2
         Top             =   570
         Width           =   7605
      End
      Begin VB.OptionButton optUpdateDocument 
         Caption         =   "&Append Log"
         Height          =   285
         Left            =   180
         TabIndex        =   4
         Top             =   1050
         Width           =   1995
      End
      Begin VB.OptionButton optNewDocument 
         Caption         =   "&New Log"
         Height          =   285
         Left            =   180
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1995
      End
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   30
      TabIndex        =   33
      Top             =   8610
      Visible         =   0   'False
      Width           =   12585
      _ExtentX        =   22199
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   32
      Top             =   8565
      Width           =   12585
      _ExtentX        =   22199
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   22146
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1170
      Top             =   6570
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":08CA
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":09DC
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":0D2E
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":0E40
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":0F52
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":1064
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":13B6
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":14C8
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Dialog.frx":15DA
            Key             =   "noEntry"
            Object.Tag             =   "noEntry"
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   2250
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1005
      Left            =   -30
      Picture         =   "Dialog.frx":16EC
      ScaleHeight     =   975
      ScaleWidth      =   12615
      TabIndex        =   31
      Top             =   -30
      Width           =   12645
   End
   Begin VB.Frame Frame5 
      Caption         =   "Well"
      Height          =   6975
      Left            =   90
      TabIndex        =   30
      Top             =   1020
      Width           =   3675
      Begin MSComctlLib.TreeView tvwWellSelector 
         Height          =   6615
         Left            =   150
         TabIndex        =   0
         Top             =   240
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   11668
         _Version        =   393217
         Indentation     =   353
         Style           =   7
         ImageList       =   "ImageList1"
         Appearance      =   1
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Output File Name:"
      Height          =   945
      Left            =   690
      TabIndex        =   28
      Top             =   6180
      Visible         =   0   'False
      Width           =   8085
      Begin VB.CommandButton cmdBrowseOutput 
         Caption         =   "..."
         Height          =   315
         Left            =   7650
         TabIndex        =   25
         Top             =   360
         Width           =   315
      End
      Begin VB.TextBox txtOutputFilePath 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   360
         Width           =   7455
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "  "
      Height          =   1695
      Left            =   3900
      TabIndex        =   27
      Top             =   3960
      Width           =   8595
      Begin VB.CheckBox chkImportLAS 
         Caption         =   "Import &LAS File"
         Height          =   285
         Left            =   150
         TabIndex        =   10
         Top             =   -30
         Width           =   1395
      End
      Begin VB.CommandButton cmdDeleteLas 
         Caption         =   "&Remove Selection"
         Height          =   400
         Left            =   6810
         TabIndex        =   13
         Top             =   1200
         Width           =   1635
      End
      Begin VB.CommandButton cmdAddLas 
         Caption         =   "Add &Files..."
         Height          =   400
         Left            =   5400
         TabIndex        =   12
         Top             =   1200
         Width           =   1335
      End
      Begin VB.ListBox lstLasFiles 
         Height          =   840
         ItemData        =   "Dialog.frx":49A2E
         Left            =   150
         List            =   "Dialog.frx":49A30
         MultiSelect     =   2  'Extended
         TabIndex        =   11
         Top             =   330
         Width           =   8295
      End
      Begin VB.TextBox txtLasFilePath 
         Height          =   315
         Left            =   240
         TabIndex        =   23
         Top             =   420
         Width           =   7845
      End
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   400
      Left            =   11055
      TabIndex        =   18
      Top             =   8070
      Width           =   1425
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "&Generate Log"
      Default         =   -1  'True
      Height          =   400
      Left            =   9555
      TabIndex        =   17
      Top             =   8070
      Width           =   1425
   End
   Begin VB.Frame Frame1 
      Caption         =   "  "
      Height          =   855
      Left            =   3900
      TabIndex        =   26
      Top             =   3030
      Width           =   8595
      Begin VB.CheckBox chkSpecifyDepth 
         Caption         =   "&Specify Depths"
         Height          =   345
         Left            =   180
         TabIndex        =   7
         Top             =   -60
         Width           =   1425
      End
      Begin VB.TextBox txtEndDepth 
         Height          =   315
         Left            =   3060
         TabIndex        =   9
         Top             =   330
         Width           =   1725
      End
      Begin VB.TextBox txtStartDepth 
         Height          =   315
         Left            =   870
         TabIndex        =   8
         Top             =   330
         Width           =   1725
      End
      Begin VB.OptionButton optCertainDepths 
         Caption         =   "&Specify Depths:"
         Height          =   345
         Left            =   6900
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   420
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.OptionButton optAllDepths 
         Caption         =   "&All Depths"
         Height          =   345
         Left            =   7290
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   210
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.Label Label4 
         Caption         =   "From"
         Height          =   195
         Left            =   240
         TabIndex        =   40
         Top             =   390
         Width           =   705
      End
      Begin VB.Label lblUnit 
         Caption         =   "m"
         Height          =   255
         Left            =   4950
         TabIndex        =   37
         Top             =   390
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "to"
         Height          =   285
         Left            =   2760
         TabIndex        =   36
         Top             =   360
         Width           =   285
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Template:"
      Enabled         =   0   'False
      Height          =   1995
      Left            =   -1680
      TabIndex        =   29
      Top             =   1260
      Visible         =   0   'False
      Width           =   8085
      Begin VB.TextBox txtTemplateFolder 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   300
         Locked          =   -1  'True
         TabIndex        =   35
         Top             =   1110
         Width           =   7515
      End
      Begin VB.ComboBox cboTemplate 
         Height          =   315
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   330
         Width           =   7755
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Current Templates Folder:"
         Height          =   345
         Left            =   300
         TabIndex        =   34
         Top             =   900
         Width           =   2325
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Change Templates Folder..."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5850
         MouseIcon       =   "Dialog.frx":49A32
         MousePointer    =   99  'Custom
         TabIndex        =   20
         Top             =   1590
         Width           =   2025
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   735
         Left            =   180
         Top             =   750
         Width           =   7755
      End
   End
End
Attribute VB_Name = "Dialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DecimalSeparator As String = "."
Const strAliasPath As String = "C:\Program Files\Advanced Logic Technology\WellCAD\Program\Alias.ini"
Const strAliasPathDefault As String = "C:\"

Private strHoleId As String

'Current instance of LogManager class
Private WithEvents objLogManager As LogManager
Attribute objLogManager.VB_VarHelpID = -1

'Encapsulates logic for well selector treeview
Private objWellSelector As WellSelector
'

Private objStartDepth As NumericTextBox

Private objEndDepth As NumericTextBox

Public strTandaFormLoad As String




'Private Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
'Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
'
'Private TBwnd As Long
'Private ShowWnd As Long


Public Property Let HoleId(ByVal Value As String)
    strHoleId = Value
End Property

Public Property Let LogManager(ByVal Value As LogManager)
    Set objLogManager = Value
End Property

Private Sub CancelButton_Click()
    
    On Error GoTo ErrorHandler
    
    'Config.Save
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    MsgBox Err.Description, vbExclamation
    Unload Me
    
End Sub



Private Sub chkImportAscii_Click()
    EnableOrDisableAsciiImport (chkImportAscii.Value = vbChecked)
End Sub

Private Sub chkImportLAS_Click()

    Config.ImportLasFile = (chkImportLAS.Value = vbChecked)
    EnableOrDisableLasImport Config.ImportLasFile
    
End Sub

Private Sub chkSpecifyDepth_Click()
    
    If chkSpecifyDepth.Value = vbChecked Then
        optCertainDepths.Value = True
    Else
        optAllDepths.Value = True
    End If
    
End Sub

Private Sub cmbBrowseAscii_Click()

    With CommonDialog
        .DialogTitle = "Select a file"
        .Filter = "Text Files (*.txt;*.csv;*.asc)|*.txt;*.csv;*.asc|All Files|*.*"
        .FilterIndex = 0
        .Flags = &H4 Or &H40000
        .FileName = ""
        .ShowOpen
        If Not .CancelError And .FileName <> "" Then
            Me.txtAsciiFilePath.Text = .FileName
        End If
    End With
    
End Sub




Private Sub cmdAddLas_Click()
    
'    If Not IsLasFileValid() Then
'        Exit Sub
'    End If
'
'    'Add to list
'    lstLasFiles.AddItem Trim$(txtLasFilePath.Text)
'    txtLasFilePath.Text = ""
    
    
    On Error GoTo ErrorHandler
    
    With CommonDialog
        .DialogTitle = "Select a LAS file"
        .Filter = "LAS Files|*.las|All Files|*.*"
        .FilterIndex = 0
        .Max = 10
        .MaxFileSize = &H7FFF
        .FileName = ""
        .Flags = &H4 Or &H40000 Or &H200 Or &H80000
        .ShowOpen
        If Not .CancelError And .FileName <> "" Then
            Dim strFileNames As Variant
            Dim i As Integer
            strFileNames = Split(.FileName, Chr(0))
            With lstLasFiles
                If UBound(strFileNames) > 0 Then
                    'Path is stored in index 0 of array files in index 1...
                    For i = 1 To UBound(strFileNames)
                        .AddItem strFileNames(0) + "\" + strFileNames(i)
                    Next
                Else
                    .AddItem strFileNames(0)
                End If
            End With
        End If
    End With
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

'Abstract   : Check whether a file path is valid and exist.
Private Function IsLasFileValid(Optional ByVal ShowMessage As Boolean = True) As Boolean
    
    IsLasFileValid = False
    
    Dim strFile As String
    strFile = Trim$(txtLasFilePath.Text)
    
    If strFile = "" Then
        If ShowMessage Then
            MsgBox "Please enter a file name.", vbExclamation
            txtLasFilePath.SetFocus
        End If
        Exit Function
    End If
    
    If Dir(strFile) = "" Then
        If ShowMessage Then
            MsgBox "File not found, please verify the correct file name was given.", vbExclamation
            txtLasFilePath.SetFocus
        End If
        Exit Function
    End If
        
    If IsStringInTheList(lstLasFiles, strFile) Then
        If ShowMessage Then
            MsgBox "File is already in the list.", vbExclamation
            txtLasFilePath.SetFocus
        End If
        Exit Function
    End If
    
    IsLasFileValid = True
    
End Function

'Abstract   : Check whether a given string is in a ListBox.
Private Function IsStringInTheList(ByVal ListBox As ListBox, ByVal StringToCheck As String) As Boolean
    
    Dim i As Integer
    For i = 1 To ListBox.ListCount
        If UCase$(StringToCheck) = UCase$(ListBox.List(i)) Then
            IsStringInTheList = True
            Exit Function
        End If
    Next i
    
    IsStringInTheList = False
    
End Function

Private Sub cmdBrowseLas_Click()
    

    
End Sub

'add YFC 20120605
Private Sub cmdBrowseAliasFile_Click()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    With CommonDialog
        .DialogTitle = "Select a file"
        .Filter = "Text Files (*.ini)|*.ini|All Files|*.*"
        .FilterIndex = 0
        .Flags = &H4 Or &H40000
        If fso.FileExists(strAliasPath) Then
            .FileName = strAliasPath
        Else
            '.Parent = strAliasPathDefault
            .InitDir = strAliasPathDefault
            .FileName = ""
        End If
        
        .ShowOpen
        If Not .CancelError And .FileName <> "" Then
            Me.txtAliasFilePath.Text = .FileName
        End If
    End With
End Sub

Private Sub cmdBrowseLogDoc_Click()

    With CommonDialog
        .DialogTitle = "Select a Borehole file"
        .Filter = "WellCAD Borehole Files|*.wcl|All Files|*.*"
        .FilterIndex = 0
        .Flags = &H4 Or &H40000
        .FileName = ""
        .ShowOpen
        If Not .CancelError And .FileName <> "" Then
            Me.txtLogDoc.Text = .FileName
        End If
    End With
    
End Sub

Private Sub cmdBrowseOutput_Click()
    
    With CommonDialog
        .DialogTitle = "Save As"
        .Filter = "Wellcad Borehole Files|*.wcl|All Files|*.*"
        .FileName = ""
        .ShowSave
        If Not .CancelError And .FileName <> "" Then
            Me.txtOutputFilePath.Text = .FileName
        End If
    End With
    
End Sub

Private Sub cmdBrowseTemplate_Click()

    With CommonDialog
        .DialogTitle = "Select a template file"
        .Filter = "Document Template Files|*.wdt|All Files|*.*"
        .FilterIndex = 0
        .Flags = &H4 Or &H40000
        .FileName = ""
        .ShowOpen
        If Not .CancelError And .FileName <> "" Then
            Me.txtTemplate.Text = .FileName
        End If
    End With
    
End Sub

Private Sub cmdDeleteLas_Click()

    If Me.lstLasFiles.SelCount = 0 Then
        MsgBox "Please select file(s) to remove.", vbExclamation
        Me.lstLasFiles.SetFocus
        Exit Sub
    End If
    
    Dim i As Integer
    For i = Me.lstLasFiles.ListCount - 1 To 0 Step -1
        If Me.lstLasFiles.Selected(i) Then
            Me.lstLasFiles.RemoveItem i
        End If
    Next i
    
'    Me.lstLasFiles.RemoveItem Me.lstLasFiles.ListIndex
    
End Sub

Private Sub Form_Load()
'    TBwnd& = FindWindow("Shell_traywnd", "")
'    ShowWnd& = ShowWindow(TBwnd&, 1)
   'Initialize tree view with selected hole id
    Set objWellSelector = New WellSelector
    objWellSelector.Init objLogManager.ConnectionString, Me.tvwWellSelector, strHoleId
    
    'Initialize control classes
    Set objStartDepth = New NumericTextBox
    objStartDepth.Init Me.txtStartDepth, ValidateDecimal
    Set objEndDepth = New NumericTextBox
    objEndDepth.Init Me.txtEndDepth, ValidateDecimal
    
    PopulateTemplateList
    
'    EnableOrDisableDepthSelection Not Config.AllDepths
    If Config.AllDepths Then
        optAllDepths.Value = True
        EnableOrDisableDepthSelection False
    Else
        optCertainDepths.Value = True
        EnableOrDisableDepthSelection True
    End If
    chkSpecifyDepth.Value = IIf(Config.AllDepths, vbUnchecked, vbChecked)
    
    If Config.NewDocument Then
        optNewDocument.Value = True
        EnableOrDisableTemplate True
        EnableOrDisableDocument False
    Else
        optUpdateDocument.Value = True
        EnableOrDisableTemplate False
        EnableOrDisableDocument True
    End If
    
    chkImportLAS.Value = IIf(Config.ImportLasFile, vbChecked, vbUnchecked)
    EnableOrDisableLasImport Config.ImportLasFile
    chkImportAscii.Value = IIf(Config.ImportAsciiFile, vbChecked, vbUnchecked)
    EnableOrDisableAsciiImport Config.ImportAsciiFile
    
    Me.txtTemplate.Text = Config.LastTemplateUsed
    Me.txtLogDoc.Text = Config.LastDocumentUsed
    Me.txtStartDepth.Text = CStr(Config.StartDepth)
    Me.txtEndDepth.Text = CStr(Config.EndDepth)
    
    'add YFC 20120605
    Me.txtAliasFilePath.Text = Config.AliasFileUsed
    
    If Not Config.LasFiles Is Nothing Then
        Dim strFile
        For Each strFile In Config.LasFiles
            Me.lstLasFiles.AddItem strFile
        Next
    End If
    
    'Assign correct unit for depth
    Me.lblUnit.Caption = UnitUtil.GetCurrentUnit("Interval_Table", "Top_Depth")
    
    'Show version number
    Me.Caption = Me.Caption + " v" + CStr(App.Major) + "." + CStr(App.Minor) '+ "." + CStr(App.Revision)
End Sub

Private Sub PopulateTemplateList()

    On Error GoTo ErrorHandler
    
    txtTemplateFolder.Text = Config.TemplateDirectory
    
    'Clear first
    cboTemplate.Clear
    
    'Populate template list
    Dim objTemplates As Collection
    Set objTemplates = objLogManager.GetTemplates()
    
    Dim strTemplate
    For Each strTemplate In objTemplates
        cboTemplate.AddItem strTemplate
    Next
    
    'By default, make the first one selected
    If cboTemplate.ListCount > 0 Then
        cboTemplate.ListIndex = 0
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbCritical
    
End Sub

Private Sub Form_Terminate()
    Set objLogManager = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    
    On Error Resume Next
    objLogManager.CloseApp
    Config.Save
    
    'ShowWnd& = ShowWindow(TBwnd&, 0)
End Sub



'Abstract   : Change template folder
Private Sub Label1_Click()
    
    Dim strFilePath As String
    With CommonDialog
        .DialogTitle = "Select any file and then click Open"
        .Filter = "All Files|*.*"
        .ShowOpen
        If .CancelError Or .FileName = "" Then
            Exit Sub
        End If
        
        strFilePath = .FileName
    End With
    
    Dim strNewFolder As String
    strNewFolder = IOUtil.GetFolderPath(strFilePath)
    
    Config.TemplateDirectory = strNewFolder
    'Config.Save
    
    PopulateTemplateList
    
    'If user click on file, make it selected
    If UCase$(Right$(strFilePath, 4)) = ".WCL" Then
        ComboBoxUtil.SelectItem cboTemplate, IOUtil.GetFileName(strFilePath)
    End If
    
End Sub

Private Sub objLogManager_ProgressChanged(ByVal Sender As Object, ByVal Progress As Integer)

    On Error Resume Next
    If Progress <= Me.ProgressBar1.Max Then
        Me.ProgressBar1.Value = Progress
    End If
    
End Sub

Private Sub OKButton_Click()

    On Error GoTo ErrorHandler

    If Trim$(objWellSelector.SelectedHoleId) = "" Then
        MsgBox "Please select a well.", vbExclamation
        Exit Sub
    End If
    
'    If Trim$(cboTemplate.Text) = "" Then
'        MsgBox "Please select a template.", vbExclamation
'        cboTemplate.SetFocus
'        Exit Sub
'    End If
'
    Dim strDocument As String
    If Me.optNewDocument.Value Then
        strDocument = Trim$(Me.txtTemplate.Text)
        If strDocument = "" Then
            MsgBox "Please enter a template.", vbExclamation
            Me.txtTemplate.SetFocus
            Exit Sub
        End If
        
        If Dir(strDocument) = "" Then
            MsgBox "The template " + strDocument + " does not exist.", vbExclamation
            Me.txtTemplate.SetFocus
            Exit Sub
        End If
        
        If UCase$(Right$(strDocument, 4)) <> ".WDT" Then
            MsgBox "Please enter a WDT file.", vbExclamation
            Me.txtTemplate.SetFocus
            Exit Sub
        End If
        
        Config.NewDocument = True
        Config.LastTemplateUsed = strDocument
    ElseIf Me.optUpdateDocument.Value Then
        strDocument = Trim$(Me.txtLogDoc.Text)
        If strDocument = "" Then
            MsgBox "Please enter a borehole document.", vbExclamation
            Me.txtLogDoc.SetFocus
            Exit Sub
        End If
        
        If Dir(strDocument) = "" Then
            MsgBox "The file " + strDocument + " does not exist.", vbExclamation
            Me.txtLogDoc.SetFocus
            Exit Sub
        End If
    
        If UCase$(Right$(strDocument, 4)) <> ".WCL" Then
            MsgBox "Please enter a WCL file.", vbExclamation
            Me.txtLogDoc.SetFocus
            Exit Sub
        End If
        Config.NewDocument = False
        Config.LastDocumentUsed = strDocument
    End If
    
    'Validate depth options
    Config.AllDepths = True
    If optCertainDepths.Value Then
    
        If Trim$(txtStartDepth.Text) = "" And Trim$(txtEndDepth.Text) = "" Then
            MsgBox "Please enter start and end depth.", vbExclamation
            txtStartDepth.SetFocus
            Exit Sub
        End If
        
        Config.AllDepths = False
        Config.StartDepth = 0
        If Trim$(txtStartDepth.Text) <> "" Then
            Config.StartDepth = CDbl(Me.txtStartDepth.Text)
        End If
        Config.EndDepth = 0
        If Trim$(txtEndDepth.Text) <> "" Then
            Config.EndDepth = CDbl(Me.txtEndDepth.Text)
        End If
        
        If Config.StartDepth = 0 And Config.EndDepth = 0 Then
            MsgBox "Start or end depth must be greater than zero.", vbExclamation
            txtStartDepth.SetFocus
            Exit Sub
        End If
        
        If Config.StartDepth > Config.EndDepth Then
            MsgBox "End depth must be greater than start depth.", vbExclamation
            Me.txtEndDepth.SetFocus
            Exit Sub
        End If
    End If
    
    Dim response As Variant
    
    
    If Config.ImportLasFile Then
        If Trim$(txtAliasFilePath.Text) = "" Then
            response = MsgBox("Alias Table is not available to map the LAS Files, do you want to continue?", vbYesNo, "Confirmation")
            If response = vbYes Then
                Config.AliasFileUsed = ""
'            ElseIf response = vbNo Then
'                Config.AliasFileUsed = Trim$(txtAliasFilePath.Text)
            Else
                txtAliasFilePath.SetFocus
                Exit Sub
            End If
        Else
            Config.AliasFileUsed = Trim$(txtAliasFilePath.Text)
        End If
    End If
    
    'Populate LAS files
    Config.ImportLasFile = chkImportLAS.Value = vbChecked
    
    If Config.ImportLasFile Then
        Config.ClearLasFiles
        If Me.lstLasFiles.ListCount > 0 Then
            Dim i As Integer
            For i = 0 To Me.lstLasFiles.ListCount - 1
                Config.LasFiles.Add Me.lstLasFiles.List(i)
            Next
        End If
        
        'Also add the one in text box if valid and not in the list yet
        If IsLasFileValid(False) Then
            Config.LasFiles.Add Trim$(Me.txtLasFilePath.Text)
        End If
    End If
    
    Config.ImportAsciiFile = chkImportAscii.Value = vbChecked
    If Config.ImportAsciiFile Then
        Dim strAsciiFile As String
        strAsciiFile = Trim$(txtAsciiFilePath.Text)
        If strAsciiFile <> "" Then
            If Dir(strAsciiFile) = "" Then
                MsgBox "File not found, please verify the correct file name was given.", vbExclamation
                txtAsciiFilePath.SetFocus
                Exit Sub
            End If
        End If
        
        Config.AsciiFile = strAsciiFile
    End If

    
    'Validate output file path
'    Dim strOutputFilePath As String
'    strOutputFilePath = Trim$(txtOutputFilePath.Text)
'
'    If strOutputFilePath = "" Then
'        MsgBox "Please enter output file name.", vbExclamation
'        txtOutputFilePath.SetFocus
'        Exit Sub
'    End If
    
'    If UCase$(Right$(strOutputFilePath, 4)) <> ".WCL" Then
'        strOutputFilePath = strOutputFilePath & ".WCL"
'    End If
    
'    If Dir(strOutputFilePath) <> "" Then
'        MsgBox strOutputFilePath & " already exists.", vbExclamation
'        txtOutputFilePath.SetFocus
'        Exit Sub
''        If vbYes <> MsgBox(Trim$(txtOutputFilePath.Text) & " already exists." & vbCrLf & "Do you want to replace it?", vbQuestion + vbYesNoCancel) Then
''            txtOutputFilePath.SetFocus
''            Exit Sub
''        End If
'    End If

    MousePointer = vbHourglass
    Me.ProgressBar1.Value = 0
    Me.ProgressBar1.Visible = True
    
    'Get template file
    Dim strTemplateFile
    strTemplateFile = IOUtil.CombinePath(Config.TemplateDirectory, Me.cboTemplate.Text & ".WCL")
    
    'Get Hole ID
    Dim strHoleId As String
    strHoleId = objWellSelector.SelectedHoleId
    
    'Get depth type
'    Dim enmDepthType As DepthType
'    enmDepthType = IIf(optMD.Value = True, MD, TVD)
    
    'Get LAS file when available and generate log
    If Trim$(Me.txtLasFilePath.Text) = "" Then
        objLogManager.GenerateLog strDocument, strHoleId, "", DepthType.TVD
    Else
        Dim strLasFilePath As String
        Dim strAliasFilePath As String
        strLasFilePath = Trim$(Me.txtLasFilePath.Text)
        strAliasFilePath = Trim$(Me.txtAliasFilePath.Text)
        objLogManager.GenerateLog strDocument, strHoleId, "", DepthType.TVD, strLasFilePath
    End If
    
    Me.ProgressBar1.Visible = False
    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbCritical
    
End Sub

Private Sub optAllDepths_Click()

    EnableOrDisableDepthSelection False
    Config.AllDepths = True
    
End Sub

Private Sub optCertainDepths_Click()
    
    EnableOrDisableDepthSelection True
    Config.AllDepths = False
    
End Sub

Private Sub optNewDocument_Click()
    
    EnableOrDisableTemplate True
    EnableOrDisableDocument False
    Config.NewDocument = True

End Sub

Private Sub optUpdateDocument_Click()

    EnableOrDisableTemplate False
    EnableOrDisableDocument True
    Config.NewDocument = False
    
End Sub

Private Sub EnableOrDisableTemplate(ByVal Enabled As Boolean)

    Me.txtTemplate.Enabled = Enabled
    Me.cmdBrowseTemplate.Enabled = Enabled
    
    Me.txtTemplate.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub EnableOrDisableDocument(ByVal Enabled As Boolean)

    Me.txtLogDoc.Enabled = Enabled
    Me.cmdBrowseLogDoc.Enabled = Enabled
    
    Me.txtLogDoc.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub EnableOrDisableDepthSelection(ByVal Enabled As Boolean)
    
    Me.txtStartDepth.Enabled = Enabled
    Me.txtEndDepth.Enabled = Enabled
    
    Me.txtStartDepth.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    Me.txtEndDepth.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub EnableOrDisableLasImport(ByVal Enabled As Boolean)
    
    Me.txtLasFilePath.Enabled = Enabled
'    Me.cmdBrowseLas.Enabled = Enabled
    Me.cmdAddLas.Enabled = Enabled
    Me.cmdDeleteLas.Enabled = Enabled
    Me.lstLasFiles.Enabled = Enabled
    
    Me.txtLasFilePath.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    Me.lstLasFiles.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub EnableOrDisableAsciiImport(ByVal Enabled As Boolean)
    
    Me.txtAsciiFilePath.Enabled = Enabled
    Me.cmbBrowseAscii.Enabled = Enabled
    
    Me.txtAsciiFilePath.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub EnableOrDisableAliasFile(ByVal Enabled As Boolean)
    
    Me.txtAliasFilePath.Enabled = Enabled
    Me.cmdBrowseAliasFile.Enabled = Enabled
    
    Me.txtAliasFilePath.BackColor = IIf(Enabled, vbWindowBackground, vbInactiveBorder)
    
End Sub

Private Sub txtLogDoc_Change()
'    Config.LastDocumentUsed = txtLogDoc.Text
End Sub

Private Sub txtTemplate_Change()
'    Config.LastTemplateUsed = txtTemplate.Text
End Sub
