VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmTemplatePropeties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Template Save"
   ClientHeight    =   5205
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7935
   Icon            =   "frmTemplatePropeties.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5205
   ScaleWidth      =   7935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Properties"
      Height          =   1095
      Left            =   120
      TabIndex        =   10
      Top             =   0
      Width           =   7695
      Begin VB.TextBox txtReportTitle 
         Height          =   315
         Left            =   1410
         TabIndex        =   1
         Top             =   240
         Width           =   4605
      End
      Begin VB.TextBox txtHeadingLogo 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   1410
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   630
         Width           =   4275
      End
      Begin VB.CommandButton cmdBrowseFigure 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5700
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdDocs 
         Caption         =   "Linked Docs..."
         Height          =   315
         Left            =   6120
         TabIndex        =   3
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Report Title"
         Height          =   315
         Left            =   120
         TabIndex        =   13
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Heading Logo"
         Height          =   315
         Left            =   120
         TabIndex        =   12
         Top             =   660
         Width           =   1215
      End
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   5160
      TabIndex        =   7
      Top             =   4680
      Width           =   1305
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6480
      TabIndex        =   8
      Top             =   4680
      Width           =   1305
   End
   Begin VB.CommandButton cmdMargins 
      Caption         =   "Page Setup..."
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   4680
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Save Template As"
      Height          =   3375
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   7695
      Begin VB.TextBox txtTemplateName 
         Height          =   315
         Left            =   1320
         TabIndex        =   5
         Top             =   2910
         Width           =   6165
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   7200
         Top             =   3360
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSComctlLib.ListView lvwTemplates 
         Height          =   2565
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   7365
         _ExtentX        =   12991
         _ExtentY        =   4524
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label Label2 
         Caption         =   "Template Name"
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   2950
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmTemplatePropeties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bOK As Boolean
Private sTemplateName As String
Private sReportTitle As String
Private sHeadingLogo As String
Private iMode As TemplatePropertyModeFlags

Public oSection As CSection

Public Enum TemplatePropertyModeFlags
   tpmProperties = 0
   tpmSaveAs = 1
End Enum


Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub



Private Sub cmdBrowseFigure_Click()
   
   With CommonDialog1
      .FileName = txtHeadingLogo.Text
      .Filter = "All Files (*.*)|*.*"
      .Filter = .Filter & "|Windows Metafile (*.wmf)|*.wmf"
      .Filter = .Filter & "|Windows Bitmap (*.bmp)|*.bmp"
      .Filter = .Filter & "|JPEG File Interchange Format (*.jpg;*.jpeg)|*.jpg;*.jpeg"
      .Filter = .Filter & "|Graphics Interchange Format (*.gif)|*.gif"
      .FilterIndex = 2
      .ShowOpen
      
      txtHeadingLogo.Text = .FileName
   End With

End Sub


Private Sub cmdDocs_Click()
Dim frmDocs As frmDocLinks
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   'ShowStatus ("Loading Linked Documents Form...")
   
   Set frmDocLinks = New frmDocLinks
   frmDocLinks.Well = g_WellID
   frmDocLinks.Hole = g_HoleID
   frmDocLinks.Show vbModal, Me
   
   If frmDocLinks.PassBack Then
      txtHeadingLogo.Text = frmDocLinks.DocPath
   End If
   
   Screen.MousePointer = vbDefault
   
   'ShowStatus ("Ready")
   
exit_sub:
   ReleaseObject frmDocLinks
   Exit Sub
   
err_handler:
'   ThisModule = Me.Name & ".mnuEdit_LinkedDocs_Click"
'   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
End Sub


Private Sub cmdMargins_Click()
Dim ofrmSection As frmSection

   Set ofrmSection = New frmSection
   
   With ofrmSection
      .OperationMode = DocumentMargin
      
      .Properties.SectionName = oSection.SectionName ' stdFuncs.CSections("DOCMARGIN").SectionName
      .Properties.StartNewPage = oSection.StartNewPage
      .Properties.OrientationLandscape = oSection.OrientationLandscape
      .Properties.Unit = oSection.Unit
      .Properties.MarginTop = oSection.MarginTop
      .Properties.MarginLeft = oSection.MarginLeft
      .Properties.MarginBottom = oSection.MarginBottom
      .Properties.MarginRight = oSection.MarginRight
      
      .Initialise
            
      .Show vbModal, Me
      
      If .bOK Then
         oSection.Unit = .Properties.Unit
         oSection.MarginTop = .Properties.MarginTop
         oSection.MarginLeft = .Properties.MarginLeft
         oSection.MarginBottom = .Properties.MarginBottom
         oSection.MarginRight = .Properties.MarginRight
         oSection.OrientationLandscape = .Properties.OrientationLandscape
         
      End If
   End With
   
   ReleaseObject ofrmSection
End Sub
Private Sub LoadListTemplates()
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim oListItem As MSComctlLib.ListItem

  With lvwTemplates
      .Appearance = cc3D
      .FullRowSelect = True
      .HideSelection = False
      .View = lvwReport
      .HideColumnHeaders = True
      .ColumnHeaders.Add , , "Available Templates", .Width - (Screen.TwipsPerPixelX * 4)
   End With
   
   RWEB_Open
   
   sSQL = "SELECT TemplateID,TemplateName,ReportTitle "
   sSQL = sSQL & " FROM RPT_Template ORDER BY TemplateName"
   
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         Set oListItem = lvwTemplates.ListItems.Add(, oRS.Fields("TemplateID").Value, oRS.Fields("TemplateName").Value)
         oRS.MoveNext
      Loop
   End If
   RWEB_Close
End Sub

Private Sub Form_Load()
   LoadListTemplates
   txtTemplateName.Text = sTemplateName
   txtReportTitle.Text = sReportTitle
   txtHeadingLogo.Text = sHeadingLogo
   
   If iMode = tpmSaveAs Then
      'me.Caption =
      OKButton.Caption = "Save"
      
      cmdMargins.Enabled = False
      cmdMargins.Visible = False
      
   End If
   
   bOK = False
End Sub

Private Sub SaveTemplateProperties()
   sTemplateName = txtTemplateName.Text
   sReportTitle = txtReportTitle.Text
   sHeadingLogo = txtHeadingLogo.Text
   
   bOK = True
End Sub
Private Function TemplateNameExists(TemplateName As String) As Boolean
    Dim oItem As ListItem
    Set oItem = lvwTemplates.FindItem(TemplateName)
    If oItem Is Nothing Then
        TemplateNameExists = False
    Else
        TemplateNameExists = True
    End If
End Function
Private Sub DeleteTemplate(TemplateName As String)
Dim sDeleteID As String
Dim bInTrans As Boolean
Dim idx As Long
Dim oItem As ListItem
  
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   Set oItem = lvwTemplates.FindItem(TemplateName)
   sDeleteID = oItem.Key
   
   RWEB_Open
   g_Conn.BeginTrans
   bInTrans = True
      
   If InStr(1, UCase(g_Conn.ConnectionString), "JET.OLEDB") = 0 Then
     NavDeleteForeignKey "RPT_Template", sDeleteID, 0, False, True
   Else
       g_Conn.Execute "DELETE FROM RPT_Template WHERE TemplateID=" & SqlChar(sDeleteID)
   End If

   g_Conn.CommitTrans
   bInTrans = False

exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   If bInTrans Then
      RWEB_Open
      g_Conn.RollbackTrans
   End If
   Resume exit_sub

End Sub
Private Sub OverwriteTemplateProperties(TemplateName As String)
    DeleteTemplate (TemplateName)
    SaveTemplateProperties
End Sub

Private Sub lvwTemplates_Click()
If lvwTemplates.ListItems.Count > 0 Then
    txtTemplateName.Text = lvwTemplates.SelectedItem.Text
End If
End Sub

Private Sub OKButton_Click()
Dim ok As Byte
    If Not TemplateNameExists(Trim(txtTemplateName.Text)) Then
        SaveTemplateProperties
        g_SavedTemplateName = Trim(txtTemplateName.Text)
        Unload Me
    Else
        ok = MsgBox("Template already exists, Do you want to overwrite existing template ?", vbQuestion + vbYesNo, "Confirmation")
        If ok = vbYes Then
            OverwriteTemplateProperties (Trim(txtTemplateName.Text))
            g_SavedTemplateName = Trim(txtTemplateName.Text)
            Unload Me
        End If
    End If
End Sub

Public Property Get OperationMode() As TemplatePropertyModeFlags
   OperationMode = iMode
End Property
Public Property Let OperationMode(ByVal vNewValue As TemplatePropertyModeFlags)
   iMode = vNewValue
End Property

Public Property Get ReturnOK() As Boolean
   ReturnOK = bOK
End Property
Public Property Let ReturnOK(ByVal vNewValue As Boolean)
   bOK = vNewValue
End Property

Public Property Get TemplateName() As String
   TemplateName = sTemplateName
End Property
Public Property Let TemplateName(ByVal vNewValue As String)
   sTemplateName = vNewValue
End Property

Public Property Get ReportTitle() As String
   ReportTitle = sReportTitle
End Property
Public Property Let ReportTitle(ByVal vNewValue As String)
   sReportTitle = vNewValue
End Property

Public Property Get HeadingLogo() As String
   HeadingLogo = sHeadingLogo
End Property
Public Property Let HeadingLogo(ByVal vNewValue As String)
   sHeadingLogo = vNewValue
End Property

