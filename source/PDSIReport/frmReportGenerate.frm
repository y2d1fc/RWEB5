VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmReportGenerate 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Generating Report"
   ClientHeight    =   1680
   ClientLeft      =   2760
   ClientTop       =   3630
   ClientWidth     =   5655
   ControlBox      =   0   'False
   Icon            =   "frmReportGenerate.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   345
      Left            =   2220
      MousePointer    =   1  'Arrow
      TabIndex        =   3
      Top             =   1230
      Width           =   1125
   End
   Begin MSComctlLib.ProgressBar prgReport 
      Height          =   285
      Left            =   660
      TabIndex        =   0
      Top             =   780
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
   End
   Begin RichTextLib.RichTextBox rtfPrint 
      DataField       =   "Drilling Summary"
      Height          =   945
      Left            =   0
      TabIndex        =   2
      Top             =   990
      Visible         =   0   'False
      Width           =   1305
      _ExtentX        =   2302
      _ExtentY        =   1667
      _Version        =   393217
      BorderStyle     =   0
      Enabled         =   0   'False
      HideSelection   =   0   'False
      ScrollBars      =   3
      RightMargin     =   0.5
      TextRTF         =   $"frmReportGenerate.frx":000C
   End
   Begin MSComctlLib.ImageList imlLessonFlag 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":008E
            Key             =   "imgCritical"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":08E0
            Key             =   "imgSerious"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":1132
            Key             =   "imgMinor"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":1984
            Key             =   "imgSuggest"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":21D6
            Key             =   "imgCross"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReportGenerate.frx":2E28
            Key             =   "imgTick"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblProcessDetail 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      Height          =   255
      Left            =   720
      TabIndex        =   4
      Top             =   420
      Width           =   2250
   End
   Begin VB.Label lblProcess 
      BorderStyle     =   1  'Fixed Single
      Height          =   525
      Left            =   660
      TabIndex        =   1
      Top             =   150
      Width           =   4575
   End
End
Attribute VB_Name = "frmReportGenerate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long


' Declare for Registry functions
Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004
Const HKEY_CURRENT_CONFIG = &H80000005
Const HKEY_DYN_DATA = &H80000006

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValue Lib "advapi32.dll" Alias "RegQueryValueA" (ByVal hKey As Long, ByVal lpSubKey As String, _
    ByVal lpValue As String, lpcbValue As Long) As Long

' Note that if you declare lpData as String, then it is necessary to pass it
' with ByVal
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias _
    "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, _
    ByVal lpReserved As Long, lpType As Long, lpData As Any, _
    lpcbData As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, _
    ByVal cbName As Long) As Long
Private Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, _
    lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, _
    ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function GetComputerName Lib "kernel32" Alias _
    "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Private Declare Function WNetGetConnection Lib "mpr.dll" Alias _
    "WNetGetConnectionA" (ByVal lpszLocalName As String, _
    ByVal lpszRemoteName As String, cbRemoteName As Long) As Long

Public ReportNodes As MSComctlLib.Nodes


Public bUserPressedCancel As Boolean

Public sReportName As String
Public sHeadingLogo As String

Public sWHAuto As String
Public sWRAuto As String
Public sWLPAuto As String
Public sSampAuto As String
Public sWSAuto As String
Public sRSWCAuto As String
Public sCoreAuto As String
Public sDGRAuto As String
Public sLWDAuto As String

Public colWHAuto As Collection
Public colWRAuto As Collection
Public colWLPAuto As Collection
Public colSampAuto As Collection
Public colWSAuto As Collection
Public colRSWCAuto As Collection
Public colCoreAuto As Collection
Public colDGRAuto As Collection
Public colLWDAuto As Collection

'Public sPreparedBy As String
Private sWellName As String

Public WithEvents stdFuncs As StdFunctions
Attribute stdFuncs.VB_VarHelpID = -1
Dim bInTitlePage As Boolean

Dim vbDoc As Object

Const CHDR_LOCATION_DETAILS = "Location Details"
Const CHDR_PARTICIPATING_INTERESTS = "Participating Interests"
Const CHDR_PRIMARY_DATES = "Primary Dates"
Const CHDR_WELL_SECTION_DATES = "Well Section Dates"
Const CHDR_WELL_STATUS = "Status"
Const CHDR_CASING_SUMMARY = "Casing Summary"
Const CHDR_HOLE_SUMMARY = "Hole Summary"
Const CHDR_WELL_COMPLETION_DETAILS = "Well Completion Details"
Const CHDR_FORMATION_TOPS = "Formation Tops"
Const CHDR_WIRELINE_LOGGING_TEMPERATURE_SUMMARY = "Wireline Logging / Temperature Summary"
Const CHDR_WIRELINE_PRESSURE_SUMMARY = "Wireline Pressure Summary"
Const CHDR_SIDEWALL_CORE_SHOT_SUMMARY = "Sidewall Core Shot Summary"
Const CHDR_SIDEWALL_CORE_RECOVERY_TABULAR_SUMMARY = "Sidewall Core Recovery Tabular Summary"
Const CHDR_ROTARY_CORING_SUMMARY = "Rotary Coring Summary"
Const CHDR_ROTARY_CORE_RECOVERY_TABULAR_SUMMARY = "Rotary Core Recovery Tabular Summary"
Const CHDR_MWD_FEWD_INTERVAL_SUMMARY = "MWD / FEWD Interval Summary"
Const CHDR_CORINGSUMMARY = "Coring Summary"

Const CHDR_GEOLOGICAL_SUMMARY = "Geological Summary"
Const CHDR_OPERATIONS_DRILLING_SUMMARY = "Operations / Drilling Summary"

Dim sngLeftMargin As Single
Dim sngTopMargin As Single
Dim sngRightMargin As Single
Dim sngBottomMargin As Single

Dim bInWirelineGroup As Boolean
Dim bInSWCGroup As Boolean
Dim bInRSWCGroup As Boolean
Dim bInCoreGroup As Boolean
Dim bInWirelinePressureGroup As Boolean
Dim bInSamplingGroup As Boolean
Dim bInDGRGroup As Boolean
Dim bInLWDGroup As Boolean

Private WordFWRTemplate As String
Private WordNormalTemplate As String

Private TemplatePath As String

Dim StyleName As String



Private Sub ShowProgress(ByVal lStep As Long, ByVal sProcess As String)
   If lStep > prgReport.Max Then
      prgReport.Max = lStep
   End If
   
   prgReport.Value = lStep
   lblProcess.Caption = sProcess
   DoEvents
End Sub

Public Sub GenerateReport()
#If EarlyBind Then
   Dim vbBookmark As Word.Bookmark
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbField As Word.Field
   Dim vbTable As Word.Table
   Dim vbFrame As Word.Frame
   Dim vbParagraph As Word.Paragraph
   Dim vbStyle As Word.style
#Else
   Dim vbBookmark As Object
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbField As Object
   Dim vbTable As Object
   Dim vbFrame As Object
   Dim vbParagraph As Object
   Dim vbStyle As Object
#End If

Dim oNode As MSComctlLib.Node
Dim iLevel As Long
Dim colNodes As Collection
Dim lSequence As Long
Dim Ctrl As Control
Dim bOldCheckSpellingAsYouType As Boolean
Dim bOldCheckGrammarWithSpelling As Boolean
Dim bOldCheckGrammarAsYouType As Boolean
Dim lvar As Long
Dim lvar2 As Long

Dim oWLGroupNode As MSComctlLib.Node
Dim lCurWHAutoIdx As Long
Dim oSWCGroupNode As MSComctlLib.Node
Dim lCurSWCAutoIdx As Long
Dim oWLPGroupNode As MSComctlLib.Node
Dim lCurWLPAutoIdx As Long
Dim oWLSPLGroupNode As MSComctlLib.Node
Dim lCurSampAutoIdx As Long
Dim oWSGroupNode As MSComctlLib.Node
Dim lCurWSAutoIdx As Long
Dim oRSWCGroupNode As MSComctlLib.Node
Dim lCurRSWCAutoIdx As Long
Dim oCoreGroupNode As MSComctlLib.Node
Dim lCurCoreAutoIdx As Long
Dim oDGRGroupNode As MSComctlLib.Node
Dim lCurDGRAutoIdx As Long

Dim oLWDGroupNode As MSComctlLib.Node
Dim lCurLWDAutoIdx As Long

Dim oRS As ADODB.Recordset
Dim sSQL As String
Dim TemplatePath As String


Dim j As Integer
Dim k As Integer
Dim firstRowValue As Integer


   On Error GoTo err_handler
   
   'Screen.MousePointer = vbHourglass
   Me.MousePointer = vbHourglass
   
   On Error Resume Next
   For Each Ctrl In Me.Controls
      'If Ctrl.MousePointer <> vbArrow Then
         Ctrl.MousePointer = vbHourglass
      'End If
   Next
   
   cmdCancel.MousePointer = vbArrow 'vbIconPointer 'vbArrow
   
   On Error GoTo err_handler
   
   'Parameters
'   Set colWHAuto = New Collection
'   Set colWRAuto = New Collection
'   Set colWLPAuto = New Collection
   Set colWSAuto = New Collection
'   Set colRSWCAuto = New Collection
'   Set colCoreAuto = New Collection
'   Set colDGRAuto = New Collection
'   Set colLWDAuto = New Collection
    'WordFWRTemplate = "FWR.dot"
    WordNormalTemplate = "Normal.dot"
    WordFWRTemplate = frmRptStyle.PrintWordFWRTemplate
    '    sLocalPath = App.Path & "\"
'    OpenSettingsRS sLocalPath
    
'    sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
'    If sDBPath = "" Then
'        UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
'        SaveSettingsRS
'        sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
'    End If
    
'    CloseSettingsRS

   Set colSampAuto = New Collection
   For lvar = 1 To colWLPAuto.Count
      colSampAuto.Add colWLPAuto(lvar)
   Next
   
   bInTitlePage = False
   
   'Get rid of Contents & Figures tables
   ReleaseObject vbTOC
   ReleaseObject vbTOF

   'prgReport.Value = 0
   ShowProgress 0, "Generating Report"
   'prgReport.Max = frmReport.tvwReport.Nodes.Count + 7
   prgReport.Max = ReportNodes.Count + 7
   prgReport.Min = 0
   
   Set colNodes = New Collection

'   Set cu = New PDSIUOM.uom
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
   
'   Set stdFuncs = frmReport.stdFuncs
   
   #If EarlyBind Then
      Set vbWord = New Word.Application 'CreateObject("Word.Application")
   #Else
      Set vbWord = CreateObject("Word.Application")
   #End If

   ReleaseObject vbTOC
   
   'Set vbWord = GetObject("", "Word.Application")
   
   With vbWord
      
      .Visible = True 'False 'True
      
      bOldCheckSpellingAsYouType = .Options.CheckSpellingAsYouType
      bOldCheckGrammarAsYouType = .Options.CheckGrammarAsYouType
      bOldCheckGrammarWithSpelling = .Options.CheckGrammarWithSpelling
      
      .Options.CheckSpellingAsYouType = False
      .Options.CheckGrammarWithSpelling = False
      .Options.CheckGrammarAsYouType = False
      
    ' sDBPath value is passed from application which created PDSIReport object
    If Right(sDBPath, 1) = "\" Then
        TemplatePath = sDBPath & WordFWRTemplate
    Else
        TemplatePath = sDBPath & "\" & WordFWRTemplate
    End If
    
    If Not FileExist(TemplatePath) Then TemplatePath = sDBPath & "\" & WordNormalTemplate
    
      
    'If FileExist(TemplatePath) Then
        Set vbDoc = .Documents.Add(Template:=TemplatePath)
    'Else
    '    Set vbDoc = .Documents.Add
    'End If
'MsgBox ".Documents.Add - Completed"
'GoTo exit_sub

    
      SetUpDocumentStyles
'MsgBox "SetUpDocumentStyles - Completed"

      HeadingsAndFooters
      
      
      'Set oNode = frmReport.tvwReport.Nodes("DOCROOT")
      Set oNode = ReportNodes("DOCROOT")
      
      lSequence = 0
      
      Do While (Not oNode Is Nothing)

         If bUserPressedCancel Then
            Exit Do
         End If

'         prgReport.Value = oNode.Index
         
         'Debug.Print oNode.Text
         
         If Not (oNode.Child Is Nothing) Then
            colNodes.Add oNode.Key
            Set oNode = oNode.Child
         ElseIf Not (oNode.Next Is Nothing) Then
            
            
            Set oNode = oNode.Next
         
         Else
            If colNodes.Count > 0 Then
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oNode = frmReport.tvwReport.Nodes(colNodes(colNodes.Count))
                     Set oNode = ReportNodes(colNodes(colNodes.Count))
                     colNodes.Remove colNodes.Count
                     
                     If bInWirelineGroup Then
                        If lCurWHAutoIdx < colWHAuto.Count Then
                           lCurWHAutoIdx = lCurWHAutoIdx + 1
                           sWHAuto = colWHAuto(lCurWHAutoIdx)
                        Else
                           bInWirelineGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                        'If bInWirelineGroup Then
                        
                     ElseIf bInSWCGroup Then
                        If lCurSWCAutoIdx < colWRAuto.Count Then
                           lCurSWCAutoIdx = lCurSWCAutoIdx + 1
                           sWRAuto = colWRAuto(lCurSWCAutoIdx)
                        Else
                           bInSWCGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                        'ElseIf bInSWCGroup Then
                     
                     ElseIf bInSamplingGroup Then
                        If bInWirelinePressureGroup Then
                           'If lCurWLPAutoIdx < colWLPAuto.Count Then
                           '
                           '   If lCurWSAutoIdx < colWSAuto.Count Then
                           '      lCurWSAutoIdx = lCurWSAutoIdx + 1
                           '      sWSAuto = colWSAuto(lCurWSAutoIdx)
                           '   Else
                           '      lCurWLPAutoIdx = lCurWLPAutoIdx + 1
                           '      'sWLPAuto = colWLPAuto(lCurWLPAutoIdx)
                           '      sSampAuto = colWLPAuto(lCurWLPAutoIdx)
                           '
                           '      lCurWSAutoIdx = 0
                           '      sWSAuto = ""
                           '      Call GetWSAutoData(sSampAuto)
                           '
                           '      If colWSAuto.Count > 0 Then
                           '         lCurWSAutoIdx = lCurWSAutoIdx + 1
                           '         sWSAuto = colWSAuto(lCurWSAutoIdx)
                           '      End If
                           '   End If
                           'Else
                              If lCurWSAutoIdx < colWSAuto.Count Then
                                 lCurWSAutoIdx = lCurWSAutoIdx + 1
                                 sWSAuto = colWSAuto(lCurWSAutoIdx)
                              Else
                                 bInSamplingGroup = False
                                 If Not (oNode.Next Is Nothing) Then
                                    Set oNode = oNode.Next
                                    Exit Do
                                 Else
                                    Set oNode = Nothing
                                 End If
                              End If
                           
                           'End If
                        Else
                           If lCurSampAutoIdx < colSampAuto.Count Then
                              
                              If lCurWSAutoIdx < colWSAuto.Count Then
                                 lCurWSAutoIdx = lCurWSAutoIdx + 1
                                 sWSAuto = colWSAuto(lCurWSAutoIdx)
                              Else
                                 lCurSampAutoIdx = lCurSampAutoIdx + 1
                                 sSampAuto = colSampAuto(lCurSampAutoIdx)
                              
                                 lCurWSAutoIdx = 0
                                 sWSAuto = ""
                                 Call GetWSAutoData(sSampAuto)
                                 
                                 If colWSAuto.Count > 0 Then
                                    lCurWSAutoIdx = lCurWSAutoIdx + 1
                                    sWSAuto = colWSAuto(lCurWSAutoIdx)
                                 Else
                                    bInSamplingGroup = False
                                    If Not (oNode.Next Is Nothing) Then
                                       Set oNode = oNode.Next
                                       Exit Do
                                    Else
                                       Set oNode = Nothing
                                    End If
                                 End If
                              End If
                              
                           Else
                              If lCurWSAutoIdx < colWSAuto.Count Then
                                 lCurWSAutoIdx = lCurWSAutoIdx + 1
                                 sWSAuto = colWSAuto(lCurWSAutoIdx)
                              Else
                                 bInSamplingGroup = False
                                 If Not (oNode.Next Is Nothing) Then
                                    Set oNode = oNode.Next
                                    Exit Do
                                 Else
                                    Set oNode = Nothing
                                 End If
                              End If
                           End If
                        End If
                        Exit Do
                        'ElseIf bInSamplingGroup Then
                     
                     ElseIf bInWirelinePressureGroup Then
                        If lCurWLPAutoIdx < colWLPAuto.Count Then
                           lCurWLPAutoIdx = lCurWLPAutoIdx + 1
                           sWLPAuto = colWLPAuto(lCurWLPAutoIdx)
                        Else
                           bInWirelinePressureGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                        'ElseIf bInWirelinePressureGroup Then
                        
                     ElseIf bInRSWCGroup Then
                        If lCurRSWCAutoIdx < colRSWCAuto.Count Then
                           lCurRSWCAutoIdx = lCurRSWCAutoIdx + 1
                           sRSWCAuto = colRSWCAuto(lCurRSWCAutoIdx)
                        Else
                           bInRSWCGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                     
                     ElseIf bInCoreGroup Then
                        If lCurCoreAutoIdx < colCoreAuto.Count Then
                           lCurCoreAutoIdx = lCurCoreAutoIdx + 1
                           sCoreAuto = colCoreAuto(lCurCoreAutoIdx)
                        Else
                           bInCoreGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                     
                     ElseIf bInDGRGroup Then
                        If lCurDGRAutoIdx < colDGRAuto.Count Then
                           lCurDGRAutoIdx = lCurDGRAutoIdx + 1
                           sDGRAuto = colDGRAuto(lCurDGRAutoIdx)
                        Else
                           bInDGRGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                     
                     ElseIf bInLWDGroup Then
                        If lCurLWDAutoIdx < colLWDAuto.Count Then
                           lCurLWDAutoIdx = lCurLWDAutoIdx + 1
                           sLWDAuto = colLWDAuto(lCurLWDAutoIdx)
                        Else
                           bInLWDGroup = False
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                        End If
                        Exit Do
                     
                     Else
                        
                        If Not (oNode.Next Is Nothing) Then
                           Set oNode = oNode.Next
                           Exit Do
                        Else
                           Set oNode = Nothing
                        End If
                     
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            
               If (oNode Is Nothing) Then
                  If colNodes.Count > 0 Then
                     Do While colNodes.Count > 0
                        'If colNodes.Count > 0 Then
                           'Set oNode = frmReport.tvwReport.Nodes(colNodes(colNodes.Count))
                           Set oNode = ReportNodes(colNodes(colNodes.Count))
                           colNodes.Remove colNodes.Count
                           
                           If Not (oNode.Next Is Nothing) Then
                              Set oNode = oNode.Next
                              Exit Do
                           Else
                              Set oNode = Nothing
                           End If
                     Loop
                  End If
               End If
            Else
               Set oNode = Nothing
            End If
         End If
         
         iLevel = colNodes.Count
         
         If Not (oNode Is Nothing) Then
            
            lSequence = lSequence + 1
            ShowProgress oNode.Index + 7, oNode.Text  'If in grouping the counter will go forward/backward
            'ShowProgress lSequence + 7, oNode.Text
            
            DoEvents
            
            bInTitlePage = False
            
            If Not (oNode Is Nothing) Then
               If oNode.Key = "Title" Then
                  bInTitlePage = True
               Else
                  If Not (oNode.Parent Is Nothing) Then
                     If oNode.Parent.Key = "Title" Then
                        bInTitlePage = True
                     End If
                  End If
               End If
            End If
            
            If Left$(oNode.Key, 5) = "DISC_" Then
               DiscussionSummary oNode.Key, oNode.Text, iLevel
            Else
               Select Case oNode.Key
                  Case "Title":                    TitlePage
                  Case "Operator":                 ContractorOperator
                  Case "WellName":                 WellName
                  Case "ReportTitle":              ReportTitle
                  Case "ReportDate":               ReportDate
                  Case "PreparedBy":               ReportPreparedBy
                  
                  Case "Table_Of_Contents":                 TableOfContents oNode.Text, iLevel
                  Case "Table_Of_Figures":                  TableOfFigures oNode.Text, iLevel
                  Case "Location_Details":                  LocationDetails vbDoc, iLevel
                  Case "Participating_Interests":           ParticipatingInterests vbDoc, iLevel
                  Case "Primary_Dates":                     PrimaryDates vbDoc, iLevel
                  Case "Well_Section_Dates":                WellSectionDates vbDoc, iLevel
                  Case "Well_Status":                       WellStatus vbDoc, iLevel
                  Case "Casing_Summary":                    CasingSummary vbDoc, iLevel
                  Case "Hole_Summary":                      HoleSummary vbDoc, iLevel
                  Case "Well_Completion_Details":           WellCompletionDetails vbDoc, iLevel
                  Case "Formation_Tops":                    FormationTops vbDoc, iLevel
                  Case "Wireline_Logging_Temperature_Summary": WirelineLogging_TemperatureSummary vbDoc, iLevel
                  Case "Wireline_Pressure_Summary":         WirelinePressureSummary vbDoc, iLevel
                  Case "Sidewall_Core_Shot_Summary":        SidewallCoreShotSummary vbDoc, iLevel
                  Case "Sidewall_Core_Recovery_Tabular_Summary": SidewallCoreRecoveryTabularSummary vbDoc, iLevel
                  Case "Rotary_Coring_Summary":             RotaryCoringSummary vbDoc, iLevel
                  Case "Rotary_Core_Recovery_Tabular_Summary": RotaryCoreRecoveryTabularSummary vbDoc, iLevel
                  Case "LWD_Summary":                       LWDSummary vbDoc, iLevel
                  Case "Coring_Summary":                    CoringSummary vbDoc, iLevel
                  Case "Geological_Summary":                GeologicalSummary oNode.Text, iLevel
                  Case "Drilling_Summary":                  DrillingSummary oNode.Text, iLevel
                  
                  Case "Cuttings_Descriptions":             CuttingsDescriptions vbDoc, iLevel
                  
                  'WELL Objects
                  Case "WELL_Diary":               WELL_Diary vbDoc, iLevel
                  Case "WELL_Operations":          WELL_DailyOperations vbDoc, iLevel
                  Case "WELL_GasSummary":          WELL_GasSummary vbDoc, iLevel
                  Case "WELL_Intervals":           WELL_Intervals vbDoc, iLevel
                  Case "WELL_HydrocarbonShows":    WELL_HydrocarbonShows vbDoc, iLevel
                  Case "WELL_MudWater":            WELL_MudWater vbDoc, iLevel
                  Case "WELL_MudOil":              WELL_MudOil vbDoc, iLevel
                  Case "WELL_BitRecord":           WELL_BitRecord vbDoc, iLevel
                  Case "WELL_BitRecordRange":      WELL_BitRecordRange vbDoc, iLevel
                  Case "WELL_BottomHoleLocation":  Well_BottomHoleLocation vbDoc, iLevel
                  Case "WELL_Sketch":              Well_Sketch vbDoc, iLevel
                  Case "WELL_TimeVsDepth":         Well_TimeDepth vbDoc, iLevel
                  
                  'Wireline Objects
                  '=================
                  Case "WL_WellData":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_WellData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_WellData vbDoc, iLevel
                        End If
                     End If
                     
                  Case "WL_SuiteData":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_SuiteData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_SuiteData vbDoc, iLevel
                        End If
                     End If
                     
                  Case "WL_HoleData":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_HoleData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_HoleData vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WL_Operations":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_Operations vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_Operations vbDoc, iLevel
                        End If
                     End If
   
                  Case "WL_Casing":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_Casing vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_Casing vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WL_WaterBaseMud":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_WaterBaseMud vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_WaterBaseMud vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WL_OilBaseMud":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_OilBaseMud vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_OilBaseMud vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WL_Temp":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_Temperature vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_Temperature vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WL_RunSummary":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_RunSummary vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_RunSummary vbDoc, iLevel
                        End If
                     End If
                  Case "WL_Horner":
                     If Not bInWirelineGroup Then
                        For lvar = 1 To colWHAuto.Count
                           sWHAuto = colWHAuto(lvar)
                           WL_Horner vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWHAuto <> "" Then
                           WL_Horner vbDoc, iLevel
                        End If
                     End If
   
                  'SWC Objects
                  '============
                  Case "SWC_ShotHeader":
                     If Not bInSWCGroup Then
                        For lvar = 1 To colWRAuto.Count
                           sWRAuto = colWRAuto(lvar)
                           SWC_ShotHeader vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWRAuto <> "" Then
                           SWC_ShotHeader vbDoc, iLevel
                        End If
                     End If
                     
                  Case "SWC_ShotTotals":
                     If Not bInSWCGroup Then
                        For lvar = 1 To colWRAuto.Count
                           sWRAuto = colWRAuto(lvar)
                           SWC_ShotTotals vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWRAuto <> "" Then
                           SWC_ShotTotals vbDoc, iLevel
                        End If
                     End If
                     
                  Case "SWC_Shots":
                     If Not bInSWCGroup Then
                        For lvar = 1 To colWRAuto.Count
                           sWRAuto = colWRAuto(lvar)
                           SWC_Shots vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWRAuto <> "" Then
                           SWC_Shots vbDoc, iLevel
                        End If
                     End If
                     
                  Case "SWC_Remarks":
                     If Not bInSWCGroup Then
                        For lvar = 1 To colWRAuto.Count
                           sWRAuto = colWRAuto(lvar)
                           SWC_Remarks vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWRAuto <> "" Then
                           SWC_Remarks vbDoc, iLevel
                        End If
                     End If
                     
                  Case "SWC_Descriptions":
                     If Not bInSWCGroup Then
                        For lvar = 1 To colWRAuto.Count
                           sWRAuto = colWRAuto(lvar)
                           SWC_ShotDescriptions vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWRAuto <> "" Then
                           SWC_ShotDescriptions vbDoc, iLevel
                        End If
                     End If
                     
                  'Wireline Pressure Objects
                  '==========================
                  Case "WLP_RunData":
                     If Not bInWirelinePressureGroup Then
                        For lvar = 1 To colWLPAuto.Count
                           sWLPAuto = colWLPAuto(lvar)
                           WLP_RunData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWLPAuto <> "" Then
                           WLP_RunData vbDoc, iLevel
                        End If
                     End If
                     
                  Case "WLP_ToolData":
                     If Not bInWirelinePressureGroup Then
                        For lvar = 1 To colWLPAuto.Count
                           sWLPAuto = colWLPAuto(lvar)
                           WLP_ToolData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWLPAuto <> "" Then
                           WLP_ToolData vbDoc, iLevel
                        End If
                     End If
                     
                  Case "WLP_PressureData":
                     If Not bInWirelinePressureGroup Then
                        For lvar = 1 To colWLPAuto.Count
                           sWLPAuto = colWLPAuto(lvar)
                           WLP_PressureData vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sWLPAuto <> "" Then
                           WLP_PressureData vbDoc, iLevel
                        End If
                     End If
                  
                  'Wireline Pressure Sampling Objects
                  '===================================
                  Case "WLSPL_Header":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                                 
                              WLSPL_Header vbDoc, iLevel
                              'Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              'InsertEndOfSection vbSection, vbCrLf
                           Next
                           
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_Header vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WLSPL_PreTest":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_PreTest vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_PreTest vbDoc, iLevel
                        End If
                     End If
                     
                  Case "WLSPL_Sampling":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_Sampling vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_Sampling vbDoc, iLevel
                        End If
                     End If
   
                  Case "WLSPL_Chamber":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_Chamber vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_Chamber vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WLSPL_GasSample":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_GasSample vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_GasSample vbDoc, iLevel
                        End If
                     End If
   
                  Case "WLSPL_HCSample":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_HCSample vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_HCSample vbDoc, iLevel
                        End If
                     End If
                  
                  Case "WLSPL_FluidSample":
                     If Not bInSamplingGroup Then
                        For lvar = 1 To colSampAuto.Count
                           sSampAuto = colSampAuto(lvar)
                           Call GetWSAutoData(sSampAuto)
                           
                           For lvar2 = 1 To colWSAuto.Count
                              sWSAuto = colWSAuto(lvar2)
                              WLSPL_FluidSample vbDoc, iLevel
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Next
                     Else
                        If sSampAuto <> "" And sWSAuto <> "" Then
                           WLSPL_FluidSample vbDoc, iLevel
                        End If
                     End If
                  
                  
                  'RSWC Objects
                  '============
                  Case "RSWC_Data":
                     If Not bInRSWCGroup Then
                        For lvar = 1 To colRSWCAuto.Count
                           sRSWCAuto = colRSWCAuto(lvar)
                           RSWC_Data vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sRSWCAuto <> "" Then
                           RSWC_Data vbDoc, iLevel
                        End If
                     End If
                     
                  Case "RSWC_Descriptions":
                     If Not bInRSWCGroup Then
                        For lvar = 1 To colRSWCAuto.Count
                           sRSWCAuto = colRSWCAuto(lvar)
                           RSWC_Descriptions vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sRSWCAuto <> "" Then
                           RSWC_Descriptions vbDoc, iLevel
                        End If
                     End If
                     
                  'Coring Objects
                  '===============
                  Case "CORE_Descriptions":
                     If Not bInCoreGroup Then
                        For lvar = 1 To colCoreAuto.Count
                           sCoreAuto = colCoreAuto(lvar)
                           CORE_Descriptions vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sCoreAuto <> "" Then
                           CORE_Descriptions vbDoc, iLevel
                        End If
                     End If
                     
                  Case "CORE_Header":
                     If Not bInCoreGroup Then
                        For lvar = 1 To colCoreAuto.Count
                           sCoreAuto = colCoreAuto(lvar)
                           CORE_Header vbDoc, iLevel
                           Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                           InsertEndOfSection vbSection, vbCrLf
                        Next
                     Else
                        If sCoreAuto <> "" Then
                           CORE_Header vbDoc, iLevel
                        End If
                     End If
                     
                  'Unit of Measure Objects
                  Case "UNIT_Category":                  UNIT_Category vbDoc, iLevel
                  Case "UNIT_Selected":                  UNIT_Selection vbDoc, iLevel
                  
                  'Lessons Objects
                  Case "LESN_Formation":                 LESN_Formation vbDoc, iLevel
                  Case "LESN_Category":                  LESN_Category vbDoc, iLevel
                  
                  'Formation Tops Objects
                  Case "TOP_Header":                     Top_Header vbDoc, iLevel
                  Case "TOP_Formations":                 TOP_Formations vbDoc, iLevel
                  
                  Case Else
                     'DGR Objects
                     '=============
                     If Left$(oNode.Key, 4) = "DGR_" Then
                        If Not bInDGRGroup Then
                           For lvar = 1 To colDGRAuto.Count
                              sDGRAuto = colDGRAuto(lvar)
                              Select Case oNode.Key
                                 Case "DGR_Header":      DGR_Header vbDoc, iLevel
                                 Case "DGR_Operations":  DGR_FieldSection "DGR_Operations", "H24_Summary", vbDoc, iLevel
                                 Case "DGR_H24Plan":     DGR_FieldSection "DGR_H24Plan", "H24_Plan", vbDoc, iLevel
                                 Case "DGR_CurrentOps":  DGR_FieldSection "DGR_CurrentOps", "Current_Operation", vbDoc, iLevel
                                 Case "DGR_Lithology":   DGR_IntervalLithology vbDoc, iLevel
                                 Case "DGR_Fluorescence":   DGR_Fluorescence vbDoc, iLevel
                                 Case "DGR_Formation":   DGR_FieldSection "DGR_Formation", "Formation_Pressure", vbDoc, iLevel
                                 Case "DGR_Sample":      DGR_FieldSection "DGR_Sample", "Sample_Data", vbDoc, iLevel
                                 Case "DGR_MudLog":      DGR_FieldSection "DGR_MudLog", "Mudlogging", vbDoc, iLevel
                                 Case "DGR_MWD":         DGR_FieldSection "DGR_MWD", "MWD_Data", vbDoc, iLevel
                                 Case "DGR_Wireline":    DGR_FieldSection "DGR_Wireline", "Wireline_Data", vbDoc, iLevel
                                 Case "DGR_Remarks":     DGR_FieldSection "DGR_Remarks", "Remarks", vbDoc, iLevel
                                 Case "DGR_GasSummary":  DGR_GasSummary vbDoc, iLevel
                                 Case "DGR_GasSummaryRanged":  DGR_GasSummaryRanged vbDoc, iLevel
                                 Case "DGR_Calcimetry":  DGR_Calcimetry vbDoc, iLevel
                                 Case "DGR_CalcSummary":  DGR_FieldSection "DGR_CalcSummary", "Calcimetry", vbDoc, iLevel
                                 Case "DGR_Geologists":  DGR_Geologists vbDoc, iLevel
                              End Select
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Else
                           If sDGRAuto <> "" Then
                              Select Case oNode.Key
                                 Case "DGR_Header":      DGR_Header vbDoc, iLevel
                                 Case "DGR_Operations":  DGR_FieldSection "DGR_Operations", "H24_Summary", vbDoc, iLevel
                                 Case "DGR_H24Plan":     DGR_FieldSection "DGR_H24Plan", "H24_Plan", vbDoc, iLevel
                                 Case "DGR_CurrentOps":  DGR_FieldSection "DGR_CurrentOps", "Current_Operation", vbDoc, iLevel
                                 Case "DGR_Lithology":   DGR_IntervalLithology vbDoc, iLevel
                                 Case "DGR_Fluorescence":   DGR_Fluorescence vbDoc, iLevel
                                 Case "DGR_Formation":   DGR_FieldSection "DGR_Formation", "Formation_Pressure", vbDoc, iLevel
                                 Case "DGR_Sample":      DGR_FieldSection "DGR_Sample", "Sample_Data", vbDoc, iLevel
                                 Case "DGR_MudLog":      DGR_FieldSection "DGR_MudLog", "Mudlogging", vbDoc, iLevel
                                 Case "DGR_MWD":         DGR_FieldSection "DGR_MWD", "MWD_Data", vbDoc, iLevel
                                 Case "DGR_Wireline":    DGR_FieldSection "DGR_Wireline", "Wireline_Data", vbDoc, iLevel
                                 Case "DGR_Remarks":     DGR_FieldSection "DGR_Remarks", "Remarks", vbDoc, iLevel
                                 Case "DGR_GasSummary":  DGR_GasSummary vbDoc, iLevel
                                 Case "DGR_GasSummaryRanged":  DGR_GasSummaryRanged vbDoc, iLevel
                                 Case "DGR_Calcimetry":  DGR_Calcimetry vbDoc, iLevel
                                 Case "DGR_CalcSummary":  DGR_FieldSection "DGR_CalcSummary", "Calcimetry", vbDoc, iLevel
                                 Case "DGR_Geologists":  DGR_Geologists vbDoc, iLevel
                              End Select
                           End If
                        End If
                     
                     
                     'LWD Objects
                     '=============
                     ElseIf Left$(oNode.Key, 4) = "LWD_" Then
                        If Not bInLWDGroup Then
                           For lvar = 1 To colLWDAuto.Count
                              sLWDAuto = colLWDAuto(lvar)
                              Select Case oNode.Key
                                 Case "LWD_RunData":     LWD_RunData vbDoc, iLevel
                                 Case "LWD_Hole":        LWD_HoleData vbDoc, iLevel
                                 Case "LWD_Drilling":    LWD_Drilling vbDoc, iLevel
                                 Case "LWD_Bit":         LWD_BitData vbDoc, iLevel
                                 Case "LWD_MudWater":    LWD_MudDataWaterBased vbDoc, iLevel
                                 Case "LWD_MudOil":      LWD_MudDataOilBased vbDoc, iLevel
                                 Case "LWD_Telemetry":   LWD_Telemetry vbDoc, iLevel
                                 Case "LWD_TelemetryBattery":   LWD_TelemetryBattery vbDoc, iLevel
                                 Case "LWD_Tool":        LWD_Tool vbDoc, iLevel
                                 Case "LWD_Operations":  LWD_Operations vbDoc, iLevel
                                 Case "LWD_Acquisition":    LWD_Acquisition vbDoc, iLevel
                                 Case "LWD_TimeAnalysis":   LWD_TimeAnalysis vbDoc, iLevel
                              End Select
                              Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
                              InsertEndOfSection vbSection, vbCrLf
                           Next
                        Else
                           If sLWDAuto <> "" Then
                              Select Case oNode.Key
                                 Case "LWD_RunData":     LWD_RunData vbDoc, iLevel
                                 Case "LWD_Hole":        LWD_HoleData vbDoc, iLevel
                                 Case "LWD_Drilling":    LWD_Drilling vbDoc, iLevel
                                 Case "LWD_Bit":         LWD_BitData vbDoc, iLevel
                                 Case "LWD_MudWater":    LWD_MudDataWaterBased vbDoc, iLevel
                                 Case "LWD_MudOil":      LWD_MudDataOilBased vbDoc, iLevel
                                 Case "LWD_Telemetry":   LWD_Telemetry vbDoc, iLevel
                                 Case "LWD_TelemetryBattery":   LWD_TelemetryBattery vbDoc, iLevel
                                 Case "LWD_Tool":        LWD_Tool vbDoc, iLevel
                                 Case "LWD_Operations":  LWD_Operations vbDoc, iLevel
                                 Case "LWD_Acquisition":    LWD_Acquisition vbDoc, iLevel
                                 Case "LWD_TimeAnalysis":   LWD_TimeAnalysis vbDoc, iLevel
                              End Select
                           End If
                        End If
                     
                     ElseIf oNode.Key = "DOCROOT" Then
                     
                     ElseIf Left$(oNode.Key, 6) = "BREAK-" Then      'SECTHDR-" Then
                        'CreateHeading oNode.Text, iLevel
                        'InsertSection stdFuncs.CSections(oNode.Key).SectionName, stdFuncs.CSections(oNode.Key).StartNewPage, stdFuncs.CSections(oNode.Key).OrientationLandscape, iLevel
                        InsertSection stdFuncs.CSections(oNode.Key), iLevel
                     
                    ElseIf Left$(oNode.Key, 4) = "REX-" Then      'SECTHDR-" Then
                        'CreateHeading oNode.Text, iLevel
                        'InsertSection stdFuncs.CSections(oNode.Key).SectionName, stdFuncs.CSections(oNode.Key).StartNewPage, stdFuncs.CSections(oNode.Key).OrientationLandscape, iLevel
                        'InsertSection stdFuncs.CSections(oNode.Key), iLevel
                        
                        REXTemplate oNode.Key, iLevel
                     
                     ElseIf Left$(oNode.Key, 7) = "HEADER-" Then
                        If Left$(oNode.Key, 10) = "HEADER-SWC" Then
                           If Not bInSWCGroup Then
                              Set oSWCGroupNode = oNode
                              bInSWCGroup = True
                              lCurSWCAutoIdx = 0
                              
                              If colWRAuto.Count > 0 Then
                                 lCurSWCAutoIdx = lCurSWCAutoIdx + 1
                                 sWRAuto = colWRAuto(lCurSWCAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        ElseIf Left$(oNode.Key, 11) = "HEADER-RSWC" Then
                           If Not bInRSWCGroup Then
                              Set oRSWCGroupNode = oNode
                              bInRSWCGroup = True
                              lCurRSWCAutoIdx = 0
                              
                              If colRSWCAuto.Count > 0 Then
                                 lCurRSWCAutoIdx = lCurRSWCAutoIdx + 1
                                 sRSWCAuto = colRSWCAuto(lCurRSWCAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        ElseIf Left$(oNode.Key, 11) = "HEADER-CORE" Then
                           If Not bInCoreGroup Then
                              Set oCoreGroupNode = oNode
                              bInCoreGroup = True
                              lCurCoreAutoIdx = 0
                              
                              If colCoreAuto.Count > 0 Then
                                 lCurCoreAutoIdx = lCurCoreAutoIdx + 1
                                 sCoreAuto = colCoreAuto(lCurCoreAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        ElseIf Left$(oNode.Key, 10) = "HEADER-WLP" Then
                           If Not bInWirelinePressureGroup Then
                              Set oWLPGroupNode = oNode
                              bInWirelinePressureGroup = True
                              lCurWLPAutoIdx = 0
                              
                              If colWLPAuto.Count > 0 Then
                                 lCurWLPAutoIdx = lCurWLPAutoIdx + 1
                                 sWLPAuto = colWLPAuto(lCurWLPAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        
                        ElseIf Left$(oNode.Key, 12) = "HEADER-WLSPL" Then
                           If Not bInSamplingGroup Then
                              Set oWLSPLGroupNode = oNode
                              bInSamplingGroup = True
                              lCurSampAutoIdx = 0
                              lCurWSAutoIdx = 0
                              
                              If bInWirelinePressureGroup Then
                                 sSampAuto = sWLPAuto
                                 sWSAuto = ""
                                 Call GetWSAutoData(sSampAuto)
                                 
                                 If colWSAuto.Count > 0 Then
                                    lCurWSAutoIdx = lCurWSAutoIdx + 1
                                    sWSAuto = colWSAuto(lCurWSAutoIdx)
                                 End If
                              Else
                                 If colSampAuto.Count > 0 Then
                                    lCurSampAutoIdx = lCurSampAutoIdx + 1
                                    sSampAuto = colSampAuto(lCurSampAutoIdx)
                                 
                                    sWSAuto = ""
                                    Call GetWSAutoData(sSampAuto)
                                    
                                    If colWSAuto.Count > 0 Then
                                       lCurWSAutoIdx = lCurWSAutoIdx + 1
                                       sWSAuto = colWSAuto(lCurWSAutoIdx)
                                    End If
                                 
                                 End If
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                           
                        ElseIf Left$(oNode.Key, 9) = "HEADER-WL" Then
                           If Not bInWirelineGroup Then
                              Set oWLGroupNode = oNode
                              bInWirelineGroup = True
                              lCurWHAutoIdx = 0
                              
                              If colWHAuto.Count > 0 Then
                                 lCurWHAutoIdx = lCurWHAutoIdx + 1
                                 sWHAuto = colWHAuto(lCurWHAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                           
                        ElseIf Left$(oNode.Key, 10) = "HEADER-DGR" Then
                           If Not bInDGRGroup Then
                              Set oDGRGroupNode = oNode
                              bInDGRGroup = True
                              lCurDGRAutoIdx = 0
                              
                              If colDGRAuto.Count > 0 Then
                                 lCurDGRAutoIdx = lCurDGRAutoIdx + 1
                                 sDGRAuto = colDGRAuto(lCurDGRAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        
                        ElseIf Left$(oNode.Key, 10) = "HEADER-LWD" Then
                           If Not bInLWDGroup Then
                              Set oLWDGroupNode = oNode
                              bInLWDGroup = True
                              lCurLWDAutoIdx = 0
                              
                              If colLWDAuto.Count > 0 Then
                                 lCurLWDAutoIdx = lCurLWDAutoIdx + 1
                                 sLWDAuto = colLWDAuto(lCurLWDAutoIdx)
                              End If
                              CreateHeading oNode.Text, iLevel
                           End If
                        
                        Else
                           CreateHeading oNode.Text, iLevel
                        End If
                        
                     ElseIf Left$(oNode.Key, 7) = "DOCHDR-" Then
                        'CreateHeading oNode.Text, iLevel
                        '"D:\Development\RWEB_Tables_Oracle.txt" 'BFR2003.pdf"
                        InsertDocument stdFuncs.CFiles(oNode.Key).FileName ', stdFuncs.CFigures(oNode.Key).Caption
                     ElseIf Left$(oNode.Key, 7) = "FIGHDR-" Then
                        'CreateHeading oNode.Text, iLevel
                        InsertFigure stdFuncs.CFigures(oNode.Key).FileName, stdFuncs.CFigures(oNode.Key).Caption
                     ElseIf Left$(oNode.Key, 8) = "TEXTHDR-" Then
                        InsertText stdFuncs.CTexts(oNode.Key).TextLabel, stdFuncs.CTexts(oNode.Key).ReportText
                     
                     ElseIf Left$(oNode.Key, 7) = "Custom_" Then
                        CustomObject oNode.Key, vbDoc, iLevel
                     
                     Else
                        MsgBox "Unknown Report Object" & vbCrLf & oNode.Key
                     End If
               End Select
       'Apply tables to a style based on ilevel
       Dim i As Byte
       Dim styleLevel As Byte
       
       'Dim ctrWOHeader As Integer
       'ctrWOHeader = 0
       Dim StyleNameNoHeader As String
       For i = 1 To vbDoc.Tables.Count
       'Check whether a table is applied using style name "RWeb_Table"
       If InStr(1, UCase(vbDoc.Tables.Item(i).style), "RWEB_TABLE") = 0 Then
                    styleLevel = iLevel
                    If styleLevel > 9 Then styleLevel = 9
                    If styleLevel < 1 Then styleLevel = 1
                    StyleName = "RWEB_Table" & Format(styleLevel, "00")
                    StyleNameNoHeader = "RWEB_Table" & Format(styleLevel, "00") & "_NoHeader"
            
                    firstRowValue = -1
                    'find first cell applied with RWEB_DataValue
                    For j = 1 To vbDoc.Tables(i).Rows.Count
                        For k = 1 To vbDoc.Tables(i).Rows(j).Cells.Count
                            
                            'If (vbDoc.Tables(i).Rows(j).Cells(k).Range.style.NameLocal = "RWEB_DataValue") And (j = 1) Then
                            '    ctrWOHeader = ctrWOHeader + 1
                            'End If
                            If vbDoc.Tables(i).Rows(j).Cells(k).Range.style.NameLocal = "RWEB_DataValue" Then
                                firstRowValue = j
                                'end loop
                                k = vbDoc.Tables(i).Rows(j).Cells.Count
                            End If
                        Next k
                        If firstRowValue = -1 Then
                            vbDoc.Tables(i).style = StyleName
                            vbDoc.Tables(i).Rows(j).HeadingFormat = True
                        ElseIf firstRowValue = 1 Then
                            vbDoc.Tables(i).style = StyleNameNoHeader
                            'vbDoc.Tables(i).Rows(firstRowValue).HeadingFormat = False
                            'vbDoc.Tables(i).ApplyStyleHeadingRows = False
                            j = vbDoc.Tables(i).Rows.Count
                        Else
                            j = vbDoc.Tables(i).Rows.Count
                        End If
                    Next j
        End If
        Next

        
            End If
            
            If oNode.Key <> "Title" And oNode.Key <> "Table_Of_Contents" And oNode.Key <> "WLSPL_Header" And (Left$(oNode.Key, 7) <> "HEADER-") Then
               Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
               InsertEndOfSection vbSection, vbCrLf
            End If
         
            'If Not (vbTOC Is Nothing) Then
            '   vbTOC.Update
            'End If
         
         End If
      
      Loop
      
      If Not (vbTOF Is Nothing) Then
         vbTOF.Update
      End If
      
      If Not (vbTOC Is Nothing) Then
         vbTOC.Update
      End If
      
      .Visible = True
   End With

exit_sub:
   On Error Resume Next
   vbWord.Options.CheckSpellingAsYouType = bOldCheckSpellingAsYouType
   vbWord.Options.CheckGrammarWithSpelling = bOldCheckGrammarWithSpelling
   vbWord.Options.CheckGrammarAsYouType = bOldCheckGrammarAsYouType
   vbWord.Visible = True
   
   ReleaseObject oNode
   ReleaseObject colNodes
   ReleaseObject Ctrl
   ReleaseObject oWLGroupNode
   ReleaseObject oSWCGroupNode
   ReleaseObject oWLPGroupNode
   ReleaseObject oWLSPLGroupNode
   ReleaseObject oWSGroupNode
   ReleaseObject oRSWCGroupNode
   ReleaseObject oCoreGroupNode
   ReleaseObject oDGRGroupNode
   ReleaseObject oLWDGroupNode
   ReleaseObject oRS
   
   ReleaseObject vbBookmark
   ReleaseObject vbSection
   ReleaseObject vbRange
   ReleaseObject vbField
   ReleaseObject vbTable
   ReleaseObject vbFrame
   ReleaseObject vbParagraph
   ReleaseObject vbStyle
   
   ReleaseObject vbWord
   
   Me.MousePointer = vbDefault
   
   Exit Sub

      
err_handler:
   MsgBox Err.number & " - " & Err.Description, vbExclamation, "Unexpected Error"
   If Err.number = 462 Then
      'Word shut down or not responding
      Resume exit_sub
   End If
   Resume exit_sub
   Resume
      'vbSection.Headers.Count
      
'      .ActiveWindow.WindowState = wdWindowStateMaximize
      '.ActiveDocument.Bookmarks("Wellname").Select
      
'      'Well Details section
'      Set vbSection = vbDoc.Sections.Add
'      Set vbRange = vbSection.Range
'      'Set vbBookmark = vbWord.ActiveDocument.Bookmarks.Add("aaa") ', vbRange)
'
'      Set vbBookmark = .ActiveDocument.Bookmarks.Add("WellDetails", vbRange)
'      vbBookmark.Select
'      'Set vbBookmark = .ActiveDocument.Bookmarks.Add("WellDetails", vbRange)
'
'      vbBookmark.Range.Text = "Well Details Section"
'      vbBookmark.Range.Paragraphs(1).Borders(wdBorderLeft).Visible = True
'      vbBookmark.Range.Paragraphs(1).Borders(wdBorderTop).Visible = True
'      vbBookmark.Range.Paragraphs(1).Borders(wdBorderRight).Visible = True
'      vbBookmark.Range.Paragraphs(1).Borders(wdBorderBottom).Visible = True
'
'      vbBookmark.Range.InsertParagraphAfter
'      vbBookmark.Range.Text = "Well Details Section"
'
'      vbBookmark.Range.InsertParagraph
'
'      Set vbSection = vbDoc.Sections.Add
'      Set vbRange = vbSection.Range
'      Set vbBookmark = .ActiveDocument.Bookmarks.Add("LocationDetails", vbRange)
'      vbBookmark.Range.InsertAfter "Location Details Section"
'      vbBookmark.Range.InsertAfter vbCrLf
      
'      vbBookmark.Range.InsertAfter vbCrLf
'
'
'      vbBookmark.Range.Paragraphs.Add
'      vbBookmark.Range.Paragraphs(2).Borders(wdBorderLeft).Visible = True
'      vbBookmark.Range.Paragraphs(2).Borders(wdBorderTop).Visible = True
'      vbBookmark.Range.Paragraphs(2).Borders(wdBorderRight).Visible = True
'      vbBookmark.Range.Paragraphs(2).Borders(wdBorderBottom).Visible = True
'      .Selection.TypeText "Well Details Section"
'
'      Set vbBookmark = .ActiveDocument.Bookmarks.Add("Wellname")
'      vbBookmark.Select
'      .Selection.TypeText Trim(sWellName)
'      .Selection.Font.Bold = True
'      .Selection.Style = "Heading 1"
'
'      .Selection.Borders(wdBorderBottom).Visible = True
'
'
'      'Formations section
''vbRange.Start = 2
''vbRange.End = 5
'vbDoc.Range.Start = 2
'vbDoc.Range.End = 5
'Set vbRange = vbDoc.Range
''vbBookmark.Range
'      Set vbSection = vbDoc.Sections.Add '( vbRange) '(
'      'vbSection.
'
'
'      Set vbBookmark = .ActiveDocument.Bookmarks.Add("Formations")
'
'      vbBookmark.Select
'      .Selection.TypeText "Formations Section"
'      .Selection.Font.Bold = True
'      .Selection.Style = "Heading 2"
'
'      .Selection.Borders(wdBorderBottom).Visible = True
'
'
'      Set vbField = vbDoc.Fields.Add(vbRange)
'      'vbField.Type = 1
'      'vbField.Code = "A new field"
'      '.Selection.Borders.Count
'
'      vbDoc.Content.InsertAfter "One"
'      vbDoc.Content.InsertAfter "Two"
'      vbDoc.Content.InsertAfter "Three" & vbCrLf
'      vbDoc.Content.InsertAfter "Four"
'
'
'      'vbDoc.Content.InsertBreak wdLineBreak
'      vbDoc.Content.InsertAfter wdLineBreak ' "Four"
'      Set vbRange = vbDoc.Sections(2).Range
'vbDoc.Range.Start = vbRange.Start
'vbDoc.Range.End = vbRange.End
'      Set vbBookmark = vbWord.ActiveDocument.Bookmarks.Add("aaa") ', vbRange)
'
'      Set vbBookmark = vbWord.ActiveDocument.Bookmarks.Add("FormationStart") ', vbRange)
'      Set vbBookmark = vbWord.ActiveDocument.Bookmarks.Add("FormationEnd") ', vbRange)
'
'      vbBookmark.Select
'      vbBookmark.Range.Text = "aaa"
'      'vbWord.Selection.TypeText "Formations Section"
      
End Sub


Private Sub TableOfContents(ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbRange As Word.Range
   Dim vbSection As Word.Section
'   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbRange As Object
   Dim vbSection As Object
'   Dim vbParagraph As Object
#End If

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   

   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
'   Set vbRange = vbSection.Range
'   vbRange.Start = vbRange.End
   
   'vbRange.InsertCrossReference WdReferenceType, WdReferenceKind
   
   'CreateHeading sHeading, iLevel   '"CONTENTS"
   CreateTOCHeading sHeading
   
   'vbRange.Text = "CONTENTS" & vbCrLf & vbCrLf
   'vbRange.Style = "RWEB_SectionHeader"
   'vbRange.Paragraphs(1).Style = "RWEB_SectionHeader01"
   'vbRange.Paragraphs(1).Alignment = wdAlignParagraphCenter
   
   InsertEndOfSection vbSection, vbCrLf
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   ReleaseObject vbTOC
   
   On Error Resume Next
   Set vbTOC = vbDoc.TablesOfContents.Add(vbRange)
   On Error GoTo err_handler
   If (vbTOC Is Nothing) Then
      GoTo exit_sub
   End If
   
   'vbdoc.TablesOfContents (1)
   'Set vbTOC = vbdoc.TablesOfContents(1)
   
   InsertEndOfSection vbSection, vbCrLf
  
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader01", 1
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader02", 2
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader03", 3
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader04", 4
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader05", 5
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader06", 6
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader07", 7
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader08", 8
   vbTOC.HeadingStyles.Add "RWEB_SectionHeader09", 9
'   vbTOC.HeadingStyles.Add "RWEB_SectionHeader10", 10
   
   'vbTOC.HeadingStyles("RWEB_TOCHeader").Delete
   
   vbTOC.Update
   
   'Next Section
   '=============
   
'   Set vbRange = vbSection.Range
'   vbRange.Start = vbRange.End
'   vbRange.InsertBreak wdSectionBreakNextPage

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
'   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub TableOfFigures(ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbRange As Word.Range
   Dim vbSection As Word.Section
'   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbRange As Object
   Dim vbSection As Object
'   Dim vbParagraph As Object
#End If
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   

   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
'   Set vbRange = vbSection.Range
'   vbRange.Start = vbRange.End
   
   'vbRange.InsertCrossReference WdReferenceType, WdReferenceKind
   
   'CreateHeading sHeading, iLevel '"FIGURES"
   CreateTOCHeading sHeading
   
   'vbRange.Text = "CONTENTS" & vbCrLf & vbCrLf
   'vbRange.Style = "RWEB_SectionHeader"
   'vbRange.Paragraphs(1).Style = "RWEB_SectionHeader01"
   'vbRange.Paragraphs(1).Alignment = wdAlignParagraphCenter
   
   InsertEndOfSection vbSection, vbCrLf
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   ReleaseObject vbTOF
   
   'vbdoc.TablesOfContents (1)
   'Set vbTOC = vbdoc.TablesOfContents(1)
   On Error Resume Next
   Set vbTOF = vbDoc.TablesOfFigures.Add(vbRange)
   On Error GoTo err_handler
   If (vbTOF Is Nothing) Then
      GoTo exit_sub
   End If
   
   InsertEndOfSection vbSection, vbCrLf
   
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader01", 1
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader02", 2
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader03", 3
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader04", 4
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader05", 5
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader06", 6
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader07", 7
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader08", 8
   vbTOF.HeadingStyles.Add "RWEB_FigureHeader09", 9
'   vbTOC.HeadingStyles.Add "RWEB_SectionHeader10", 10
   
   vbTOF.Update
   
   'Next Section
   '=============
   
'   Set vbRange = vbSection.Range
'   vbRange.Start = vbRange.End
'   vbRange.InsertBreak wdSectionBreakNextPage
exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
'   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub ContractorOperator()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
Dim rsWell As ADODB.Recordset
Dim sSQL As String
Dim sContractorOperator As String
   
   On Error GoTo err_handler
   
   sSQL = "SELECT Contract_Operator"
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
      
   RWEB_Open
   Set rsWell = New ADODB.Recordset
   rsWell.CursorLocation = adUseClient
   rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   If rsWell.State = adStateOpen Then
      Set rsWell.ActiveConnection = Nothing
      If Not rsWell.EOF Then
         If Not IsNull(rsWell.Fields("Contract_Operator").Value) Then
            sContractorOperator = rsWell.Fields("Contract_Operator").Value
         End If
      End If
   End If
   RWEB_Close

   ReleaseObject rsWell

   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   'vbRange.Text = sContractorOperator & vbCrLf & vbCrLf & vbCrLf
   vbRange.InsertAfter sContractorOperator & vbCrLf & vbCrLf & vbCrLf
      
   vbRange.Font.Bold = True
   vbRange.Font.Size = 18
   vbRange.Font.Name = "Arial"
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter

exit_sub:
   ReleaseObject rsWell
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".ContractorOperator"
   Resume exit_sub

End Sub


Private Sub WellName()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
Dim rsWell As ADODB.Recordset
Dim sSQL As String
Dim sContractorOperator As String
Dim sWellTitle As String

   On Error GoTo err_handler
   
   sSQL = "SELECT Well,WellType"
   sSQL = sSQL & " FROM  Well_Table,tblSidetrack "
   sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlGUID(g_WellID)
   sSQL = sSQL & " AND Well_Table.Seq = tblSidetrack.WellID"
   sSQL = sSQL & " ORDER BY ko_depth"
      
   RWEB_Open
   Set rsWell = New ADODB.Recordset
   rsWell.CursorLocation = adUseClient
   rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   If rsWell.State = adStateOpen Then
      Set rsWell.ActiveConnection = Nothing
      If Not rsWell.EOF Then
         If Not IsNull(rsWell.Fields("Well").Value) Then
            sWellName = rsWell.Fields("Well").Value
         End If
         sWellTitle = ""
         Do While Not rsWell.EOF
            sWellTitle = sWellTitle & rsWell.Fields("Well").Value
            If Not IsNull(rsWell.Fields("WellType")) Then
               If UCase(rsWell.Fields("WellType")) <> "MAIN" Then
                  sWellTitle = sWellTitle & "-" & rsWell.Fields("WellType")
               End If
               sWellTitle = sWellTitle & vbCrLf
            End If
            rsWell.MoveNext
         Loop
         
      End If
   End If
   RWEB_Close

   ReleaseObject rsWell

   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   'vbParagraph.Range = sWellTitle & vbCrLf & vbCrLf
   'vbRange.InsertParagraph
   vbRange.InsertAfter sWellTitle & vbCrLf & vbCrLf
      
   vbRange.Font.Bold = True
   vbRange.Font.Size = 18
   vbRange.Font.Name = "Arial"
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter

exit_sub:
   ReleaseObject rsWell
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".WellName"
   Resume exit_sub

End Sub


Private Sub ReportTitle()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
   
   On Error GoTo err_handler
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   'vbRange.Text = sReportName & vbCrLf & vbCrLf & vbCrLf
   vbRange.InsertAfter sReportName & vbCrLf & vbCrLf & vbCrLf
      
   vbRange.Font.Bold = True
   vbRange.Font.Size = 16
   vbRange.Font.Name = "Arial"
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".ReportTitle"
   Resume exit_sub

End Sub


Public Sub InsertText(ByVal sTextLabel As String, ByVal sTxt As String)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
   
   On Error GoTo err_handler
   
   If Trim$(sTxt) = "" Then
      Exit Sub
   End If
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   'vbRange.Text = sTextLabel & ": " & vbTab
   vbRange.InsertAfter sTextLabel & ": " & vbTab
   vbRange.Font.Bold = True
   vbRange.Font.Size = 9
      
   vbRange.Start = vbRange.End
   If UCase(sTxt) = "{DATE}" Then
      sTxt = Format(Now(), "dd-Mmm-yyyy")
   End If
   
   'vbRange.Text = sTxt & vbCrLf
   vbRange.InsertAfter sTxt & vbCrLf
   vbRange.Font.Bold = False
   vbRange.Font.Size = 10
   
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter 'Right

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".InsertText"
   Resume exit_sub

End Sub


Private Sub ReportDate()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
   
   On Error GoTo err_handler
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   vbRange.Text = "DATE: " & vbTab
   vbRange.Font.Bold = True
   vbRange.Font.Size = 9
      
   vbRange.Start = vbRange.End
   vbRange.Text = Format(Now(), "dd-Mmm-yyyy") & vbCrLf
   vbRange.Font.Bold = False
   vbRange.Font.Size = 10
   
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphRight

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".ReportDate"
   Resume exit_sub

End Sub


Private Sub ReportPreparedBy()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If
   
   On Error GoTo err_handler
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   Set vbRange = vbParagraph.Range
   vbRange.Text = "PREPARED BY: " & vbTab
   vbRange.Font.Bold = True
   vbRange.Font.Size = 9
'
'   vbRange.Start = vbRange.End
'   vbRange.Text = "Mikey Mouse"
'   vbRange.Font.Bold = False
'   vbRange.Font.Size = 10
   
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphRight

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".ReportPreparedBy"
   Resume exit_sub

End Sub


Private Sub TitlePage()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
#End If

   On Error GoTo err_handler
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   'Create a new Section following
   'Next Section
   '=============
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   vbRange.InsertBreak wdSectionBreakNextPage
   
   'Set vbSection = vbDoc.Sections.Add
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
   
   'If bUseTitlePage Then
      'vbdoc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
      vbSection.PageSetup.DifferentFirstPageHeaderFooter = True
   'End If
   
   vbSection.PageSetup.LeftMargin = vbWord.CentimetersToPoints(1.5)
   vbSection.PageSetup.RightMargin = vbWord.CentimetersToPoints(1.5)
   vbSection.PageSetup.Orientation = wdOrientPortrait
   'vbSection.Borders.ApplyPageBordersToAllSections
   
   vbSection.Borders(wdBorderTop).Visible = True
   vbSection.Borders(wdBorderTop).LineStyle = wdLineStyleSingle    'wdLineStyleDouble
   vbSection.Borders(wdBorderTop).LineWidth = wdLineWidth100pt ' wdLineWidth050pt
   
   vbSection.Borders(wdBorderBottom).Visible = True
   vbSection.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
   vbSection.Borders(wdBorderBottom).LineWidth = wdLineWidth100pt
   
   vbSection.Borders(wdBorderLeft).Visible = True
   vbSection.Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
   vbSection.Borders(wdBorderLeft).LineWidth = wdLineWidth100pt
   
   vbSection.Borders(wdBorderRight).Visible = True
   vbSection.Borders(wdBorderRight).LineStyle = wdLineStyleSingle
   vbSection.Borders(wdBorderRight).LineWidth = wdLineWidth100pt
   
exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject vbParagraph
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub HeadingsAndFooters()
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbParagraph As Word.Paragraph
   Dim vbFrame As Word.Frame
   Dim vbField As Word.Field
   'Dim oInlineShape As Word.InlineShape
   Dim oShape As Word.Shape
#Else
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbParagraph As Object
   Dim vbFrame As Object
   Dim vbField As Object
   'Dim oInlineShape As Object
   Dim oShape As Object
#End If

Dim oMargSection As CSection
Dim lStart As Long
Dim sngRatio As Double
   
   'Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   ReleaseObject oMargSection
   On Error Resume Next
   Set oMargSection = stdFuncs.CSections("DOCMARGIN")
   If oMargSection Is Nothing Then
      Set oMargSection = New CSection
      oMargSection.MarginTop = 2
      oMargSection.MarginBottom = 2
      oMargSection.MarginLeft = 1.5
      oMargSection.MarginRight = 1.5
      oMargSection.OrientationLandscape = False
      oMargSection.Unit = 0   'Centimeters
   End If
   On Error GoTo 0

   If oMargSection.Unit = 0 Then
      sngLeftMargin = vbWord.CentimetersToPoints(oMargSection.MarginLeft) '1.5
      sngRightMargin = vbWord.CentimetersToPoints(oMargSection.MarginRight)   '1.5
      sngTopMargin = vbWord.CentimetersToPoints(oMargSection.MarginTop)    '2.5
      sngBottomMargin = vbWord.CentimetersToPoints(oMargSection.MarginBottom) '2.5
   ElseIf oMargSection.Unit = 1 Then
      sngLeftMargin = vbWord.InchesToPoints(oMargSection.MarginLeft) '1.5
      sngRightMargin = vbWord.InchesToPoints(oMargSection.MarginRight)   '1.5
      sngTopMargin = vbWord.InchesToPoints(oMargSection.MarginTop)    '2.5
      sngBottomMargin = vbWord.InchesToPoints(oMargSection.MarginBottom) '2.5
   End If
      

   If Not oMargSection.OrientationLandscape Then
      vbSection.PageSetup.Orientation = wdOrientPortrait
   Else
      vbSection.PageSetup.Orientation = wdOrientLandscape
   End If

   vbSection.PageSetup.LeftMargin = sngLeftMargin
   vbSection.PageSetup.RightMargin = sngRightMargin
   vbSection.PageSetup.TopMargin = sngTopMargin
   vbSection.PageSetup.BottomMargin = sngBottomMargin

   vbSection.Borders(wdBorderTop).Visible = False
   vbSection.Borders(wdBorderBottom).Visible = False
   vbSection.Borders(wdBorderLeft).Visible = False
   vbSection.Borders(wdBorderRight).Visible = False
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   'vbSection.Headers(wdHeaderFooterFirstPage).PageNumbers
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   vbSection.Range.Paragraphs.Alignment = wdAlignParagraphLeft

'prgReport.Value = 6
ShowProgress 6, "Page Headers"
   
   'Set up Page Header
   '-------------------
   
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderTop).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderBottom).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderLeft).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderRight).Visible = True
   'Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
   'vbRange.Text = " " & vbCrLf
   
   'Well Name
   Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
   
'   vbRange.ParagraphFormat.TabStops.ClearAll
'   vbRange.ParagraphFormat.TabStops.Add vbSection.PageSetup.PageWidth, wdAlignTabRight
   'vbSection.PageSetup.PageWidth
'vbSection.Headers(1).Range.f
'   Set vbFrame = vbRange.Frames.Add(vbRange)
'   Set vbRange = vbFrame.Range
   'vbRange.Text = sWellName
   vbRange.Paragraphs(1).TabStops.ClearAll
   vbRange.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0)
   With vbSection.PageSetup
      vbRange.Paragraphs(1).TabStops.Add (.PageWidth - .LeftMargin - .RightMargin), wdAlignTabRight
   End With
   'vbSection.PageSetup.LeftMargin
   'vbRange.Paragraphs(1).Range.InsertAfter sWellName
   Set vbRange = vbRange.Paragraphs(1).Range
   
   sWellName = GetWellName
   
   vbRange.Font.Name = "Arial"
   vbRange.Font.Size = 9
   vbRange.Font.Bold = True
   vbRange.Font.Italic = True
   vbRange.InsertAfter sWellName
   
   On Error GoTo FinishedLogo
   Set oShape = vbSection.Headers(wdHeaderFooterPrimary).Shapes.AddPicture(sHeadingLogo, LinkToFile:=False, SaveWithDocument:=True)
   If vbSection.Headers(wdHeaderFooterPrimary).Shapes.Count > 0 Then
      Set oShape = vbSection.Headers(wdHeaderFooterPrimary).Shapes(1)
      oShape.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
      oShape.Left = 0
      oShape.RelativeVerticalPosition = wdRelativeVerticalPositionParagraph 'Page 'Margin
      oShape.Top = 0
      sngRatio = (vbSection.PageSetup.HeaderDistance / oShape.Height)
      oShape.ScaleHeight sngRatio, True
      oShape.ScaleWidth sngRatio, True
   End If
   vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs(1).LeftIndent = oShape.Width

FinishedLogo:
   If Err.number <> 0 Then
      If Err.number <> 5152 Then
      '   If nRetries < 100 Then
      '      DoEvents
      '      nRetries = nRetries + 1
      '      Resume
      '   End If
         MsgBox Err.number & " " & Err.Description
      'Resume
      End If
   End If
   On Error GoTo 0
   'vbRange.Text = sWellName
   

'   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
'
''   vbFrame.Width = vbWord.CentimetersToPoints(8)
'
'   vbFrame.HeightRule = wdFrameAuto

'   vbFrame.Borders(wdBorderTop).Visible = False
'   vbFrame.Borders(wdBorderBottom).Visible = False
'   vbFrame.Borders(wdBorderLeft).Visible = False
'   vbFrame.Borders(wdBorderRight).Visible = False

   'Report Name
'   Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
'   vbRange.Start = vbRange.End
'   Set vbFrame = vbRange.Frames.Add(vbRange)
'   Set vbRange = vbFrame.Range
   lStart = vbRange.End
   vbRange.Start = vbRange.End
'   vbRange.Text = sReportName
vbRange.InsertAfter vbTab & sReportName '& vbCr
   vbRange.Start = lStart
   vbRange.Font.Name = "Times New Roman"
   vbRange.Font.Size = 9
   vbRange.Font.Bold = False
   vbRange.Font.Italic = True
   
'   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight
'
'   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
'   vbFrame.Width = vbWord.CentimetersToPoints(6)
'   vbFrame.HeightRule = wdFrameAuto
'
'   vbFrame.Borders(wdBorderTop).Visible = False
'   vbFrame.Borders(wdBorderBottom).Visible = False
'   vbFrame.Borders(wdBorderLeft).Visible = False
'   vbFrame.Borders(wdBorderRight).Visible = False
'
'   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
'   vbFrame.HorizontalPosition = wdFrameRight
   
   'Page Numbering
'   Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
'   vbRange.Start = vbRange.End
'   Set vbFrame = vbRange.Frames.Add(vbRange)
'
'   Set vbRange = vbFrame.Range

lStart = vbRange.End
vbRange.Start = vbRange.End

'Set vbParagraph = vbRange.Paragraphs.Add(vbRange)
Set vbParagraph = vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs.Add  '(2).Range.Text
Set vbParagraph = vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs(vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count)

'   vbRange.Text = "Page "
   Set vbRange = vbParagraph.Range
   lStart = vbRange.Start
   vbRange.Start = vbRange.End
   lStart = vbRange.Start
vbRange.Text = vbTab & "Page x of y"

'
'   Set vbRange = vbFrame.Range
'x   vbRange.Start = vbRange.End - 1
   vbRange.Start = lStart + Len("Page ") + 1
   vbRange.End = vbRange.Start + 1
   vbRange.Text = ""
   
   'Set vbField = vbFrame.Range.Fields.Add(vbRange, wdFieldPage)
   Set vbField = vbParagraph.Range.Fields.Add(vbRange, wdFieldPage)
   
   'Set vbRange = vbParagraph.Range
'x   vbRange.Start = vbRange.End
'x   vbRange.Text = "of "
'
'   Set vbRange = vbFrame.Range
   vbRange.End = vbParagraph.Range.End - 1 ' - 3
   vbRange.Start = vbRange.End - 1
   vbRange.Text = ""

   'Set vbField = vbFrame.Range.Fields.Add(vbRange, wdFieldNumPages)
   Set vbField = vbParagraph.Range.Fields.Add(vbRange, wdFieldNumPages)
'
'   Set vbRange = vbFrame.Range
'   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight
'vbRange.InsertAfter vbTab & "Page x of y"
vbRange.Start = lStart
vbRange.End = vbParagraph.Range.End
   vbRange.Font.Name = "Times New Roman"
   vbRange.Font.Size = 9
   vbRange.Font.Bold = True
   vbRange.Font.Italic = True

'   vbFrame.WidthRule = wdFrameExact 'wdFrameExact'wdFrameAuto
'   vbFrame.Width = vbWord.CentimetersToPoints(6)
'   vbFrame.HeightRule = wdFrameAuto
'   'vbFrame.HeightRule = wdFrameExact
'   'vbFrame.Height = 1
'
'   vbFrame.Borders(wdBorderTop).Visible = False
'   vbFrame.Borders(wdBorderBottom).Visible = False
'   vbFrame.Borders(wdBorderLeft).Visible = False
'   vbFrame.Borders(wdBorderRight).Visible = False
'
'   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
'   vbFrame.HorizontalPosition = wdFrameRight
   
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderTop).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderBottom).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderLeft).Visible = True
   'vbSection.Headers(wdHeaderFooterPrimary).Range.Borders(wdBorderRight).Visible = True
   
   'vbFrame.RelativeVerticalPosition = wdRelativeVerticalPositionPage
   'vbFrame.RelativeVerticalPosition = wdRelativeVerticalPositionPage
   'vbFrame.VerticalPosition = vbSection.PageSetup.TopMargin 'vbFrame.Height
   
   'vbSection.PageSetup.TopMargin = vbWord.CentimetersToPoints(1.5)
   
   'vbFrame.RelativeVerticalPosition = wdRelativeVerticalPositionMargin
   'vbFrame.VerticalPosition = wdFrameBottom
   
vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs(vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count).Borders(wdBorderBottom).Visible = True
vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs(vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs(vbSection.Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count).Borders(wdBorderBottom).LineWidth = wdLineWidth025pt

'prgReport.Value = 7
ShowProgress 7, "Page Footers"

   'Set up Page Footer
   '-------------------
   
   vbSection.Footers(wdHeaderFooterPrimary).Range.Borders(wdBorderTop).Visible = True
   
   Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
   vbRange.Paragraphs(1).TabStops.ClearAll
   With vbSection.PageSetup
      vbRange.Paragraphs(1).TabStops.Add (.PageWidth - .LeftMargin - .RightMargin), wdAlignTabRight
   End With
   
   'Copyright
   Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
   Set vbFrame = vbRange.Frames.Add(vbRange)
   Set vbRange = vbFrame.Range
   
   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
   vbFrame.Width = vbWord.CentimetersToPoints(8)
   vbFrame.HeightRule = wdFrameAuto
   
   vbFrame.Borders(wdBorderTop).Visible = False
   vbFrame.Borders(wdBorderBottom).Visible = False
   vbFrame.Borders(wdBorderLeft).Visible = False
   vbFrame.Borders(wdBorderRight).Visible = False
   
   'Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range.Frames(1).Range
   vbRange.Text = "Copyright "
   vbRange.Font.Name = "Arial" ' (Western)"
   vbRange.Font.Size = 6
   vbRange.Font.Bold = False 'True
   
   vbRange.Start = vbRange.End
   vbRange.Text = Chr$(227)
   vbRange.Font.Name = "Symbol"
   vbRange.Font.Size = 8
   vbRange.Font.Bold = False
   
   vbRange.Start = vbRange.End
   vbRange.Text = "Petroleum Data Systems Intl. Pty Ltd. 2002-2003 " & vbCrLf & "All rights Reserved."
   vbRange.Font.Name = "Arial" ' (Western)"
   vbRange.Font.Size = 6
   vbRange.Font.Bold = False 'True
   
   
'      Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range
'      vbRange.Start = vbRange.End
'      Set vbFrame = vbRange.Frames.Add(vbRange)
'      Set vbRange = vbFrame.Range
'      Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range.Frames(1).Range
'      'vbFrame.Range.Text
'      vbRange.Text = "Copyright "
'      vbRange.Font.Name = "Arial (Western)"
'      vbRange.Font.Size = 6
'      vbRange.Font.Bold = True
   
   'Print Date/Time
   Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
'   Set vbFrame = vbRange.Frames.Add(vbRange)
   
'   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
'   vbFrame.Width = vbWord.CentimetersToPoints(6)
'   vbFrame.HeightRule = wdFrameAuto
'
'   vbFrame.Borders(wdBorderTop).Visible = False
'   vbFrame.Borders(wdBorderBottom).Visible = False
'   vbFrame.Borders(wdBorderLeft).Visible = False
'   vbFrame.Borders(wdBorderRight).Visible = False
'
'   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
'   vbFrame.HorizontalPosition = wdFrameRight
   
'   Set vbRange = vbFrame.Range
   'Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range.Frames(1).Range
   vbRange.Text = vbTab & "Report Printed on: " & Format(Date, "dd-Mmm-yyyy") & " at " & Format(Now, "hh:mm")
   vbRange.Font.Name = "Arial"
   vbRange.Font.Size = 8
   vbRange.Font.Bold = False
   
'   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight

   vbSection.Footers(wdHeaderFooterPrimary).Range.Paragraphs(1).Borders(wdBorderTop).Visible = True
   vbSection.Footers(wdHeaderFooterPrimary).Range.Paragraphs(1).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
   vbSection.Footers(wdHeaderFooterPrimary).Range.Paragraphs(1).Borders(wdBorderTop).LineWidth = wdLineWidth050pt

exit_sub:
   ReleaseObject vbParagraph
   ReleaseObject vbSection
   ReleaseObject vbRange
   ReleaseObject vbFrame
   ReleaseObject vbField
   ReleaseObject oShape
   ReleaseObject oMargSection

   Exit Sub
End Sub


#If EarlyBind Then
   Public Sub LocationDetails(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub LocationDetails(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
'Dim rs As ADODB.Recordset
'Dim rsHeader As ADODB.Recordset
'Dim rsDetail As ADODB.Recordset
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Location_Details")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
 
   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = "SELECT Well,Contract_Operator,Location,Permit,Class_Name AS Status,Rig_Name,Water_Depth,Rig_RT_Above_Datum, "
         sSQL = sSQL & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, "
         sSQL = sSQL & " UTM_Zone, Ellipsoid_ID, Cost_Code, "
         sSQL = sSQL & " DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, "
         sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary "

         sSQL = sSQL & " FROM  Well_Table, LU_Well_Classification "
         sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
         sSQL = sSQL & " AND Well_Table.StatusID = LU_Well_Classification.WellClassID (+) "
      Else
         sSQL = "SELECT Well,Contract_Operator,Location,Permit,Class_Name AS 'Status',Rig_Name,Water_Depth,Rig_RT_Above_Datum," _
            & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, " _
            & " UTM_Zone, Ellipsoid_ID, Cost_Code, "
         sSQL = sSQL & " DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, "
         sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary "
         sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
            & " WHERE Seq = " & SqlGUID(g_WellID)
      End If
      
      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close


      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      'lRowData = lRow + 1
      
'      Set vbRange = vbTable.Range
'      vbRange.Start = vbRange.End
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 8, 4)

'      Set oLayer = oRptObject.CLayers(1)
'      vbTable.Rows(2).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
'      vbTable.Rows(2).Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
'      vbTable.Rows(2).Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
'      vbTable.Rows(2).Cells(4).Width = sngSectionWidth - vbTable.Rows(2).Cells(1).Width - vbTable.Rows(2).Cells(2).Width - vbTable.Rows(2).Cells(3).Width
      
      ReleaseObject vbTable
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      lRowData = 1
      For Each oLayer In oRptObject.CLayers
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)
         
         lRow = lRow + 1
         
         lCol = 0
         sngRowWidth = 0
         For Each oComp In oLayer.CComponents
            lCol = lCol + 1
            If lCol <> oLayer.CComponents.Count Then
               vbTable.Cell(lRow, lCol).Width = sngSectionWidth * (oComp.WidthPct / 100)
               sngRowWidth = sngRowWidth + vbTable.Cell(lRow, lCol).Width
            Else
               vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
            End If
         Next
      Next
      
      'For lRow = 3 To 9
      '   For lCol = 1 To 4
      '      vbTable.Rows(lRow).Cells(lCol).Width = vbTable.Rows(lRow - 1).Cells(lCol).Width
      '   Next
      'Next
      
      'Border the data
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      
      DataHeaderText "Latitude:", vbTable.Cell(lRowData, 1).Range
      DataHeaderText "Longitude:", vbTable.Cell(lRowData + 1, 1).Range
      DataHeaderText "UTM Easting (m):", vbTable.Cell(lRowData + 2, 1).Range
      DataHeaderText "UTM Northing (m):", vbTable.Cell(lRowData + 3, 1).Range
      DataHeaderText "UTM Zone:", vbTable.Cell(lRowData + 4, 1).Range
      DataHeaderText "Geodetic Datum:", vbTable.Cell(lRowData + 5, 1).Range
      DataHeaderText "Geodetic Ellipsoid:", vbTable.Cell(lRowData + 6, 1).Range
      DataHeaderText "Permit:", vbTable.Cell(lRowData + 7, 1).Range
      
      DataHeaderText "Seismic Reference:", vbTable.Cell(lRowData, 3).Range
      DataHeaderText "Rig:", vbTable.Cell(lRowData + 1, 3).Range
      DataHeaderText "Permanent Datum:", vbTable.Cell(lRowData + 2, 3).Range
      DataHeaderText "Rig RT to Datum:", vbTable.Cell(lRowData + 3, 3).Range
      DataHeaderText "GL Elevation:", vbTable.Cell(lRowData + 4, 3).Range
      DataHeaderText "Water Depth:", vbTable.Cell(lRowData + 5, 3).Range
      DataHeaderText "", vbTable.Cell(lRowData + 6, 3).Range
      DataHeaderText "", vbTable.Cell(lRowData + 7, 3).Range
      
      If Not IsNull(rsWell.Fields("Lat_Deg").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Lat_Deg").Value), "000") & Chr$(176)
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Min").Value, "00") & "'"
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Sec").Value, "00.000") & Chr$(34)
         If rsWell.Fields("Lat_Deg").Value < 0 Then
            sTxt = sTxt & " South"
         Else
            sTxt = sTxt & " North"
         End If

         DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Long_Deg").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Long_Deg").Value), "000") & Chr$(176)
         sTxt = sTxt & " " & Format(rsWell.Fields("Long_Min").Value, "00") & "'"
         sTxt = sTxt & " " & Format(rsWell.Fields("Long_Sec").Value, "00.000") & Chr$(34)
         If rsWell.Fields("Long_Deg").Value < 0 Then
            sTxt = sTxt & " West"
         Else
            sTxt = sTxt & " East"
         End If
         DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Easting").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Easting").Value), "###,##0.000")
         If rsWell.Fields("Easting").Value < 0 Then
            sTxt = sTxt & " W"
         Else
            sTxt = sTxt & " E"
         End If
         DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Northing").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Northing").Value), "###,##0.000")
         If rsWell.Fields("Northing").Value < 0 Then
            sTxt = sTxt & " S"
         Else
            sTxt = sTxt & " N"
         End If
         DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      End If
      If Not IsNull(rsWell.Fields("UTM_Zone").Value) Then
         DataValueText Format(rsWell.Fields("UTM_Zone").Value, "0"), vbTable.Cell(lRowData + 4, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Datum_ID").Value) Then
         DataValueText GetDatum(rsWell.Fields("Datum_ID").Value), vbTable.Cell(lRowData + 5, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Ellipsoid_ID").Value) Then
         DataValueText GetElipsoid(rsWell.Fields("Ellipsoid_ID").Value), vbTable.Cell(lRowData + 6, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Licence_Number").Value) Then
         DataValueText rsWell.Fields("Licence_Number").Value, vbTable.Cell(lRowData + 7, 2).Range
      End If
      
      If Not IsNull(rsWell.Fields("Seismic_Reference").Value) Then
         DataValueText rsWell.Fields("Seismic_Reference"), vbTable.Cell(lRowData, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Rig_Name").Value) Then
         DataValueText rsWell.Fields("Rig_Name").Value, vbTable.Cell(lRowData + 1, 4).Range
      End If
      If Not IsNull(rsWell.Fields("WEAuto").Value) Then
         DataValueText GetElevation(rsWell.Fields("WEAuto").Value), vbTable.Cell(lRowData + 2, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Rig_RT_above_Datum").Value) Then
         sRigRTAboveDatum = cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell.Fields("Rig_RT_above_Datum").Value)
         sTxt = Format(sRigRTAboveDatum, "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Rig_RT_above_Datum") & ")"
         DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range
      End If
      If Not IsNull(rsWell.Fields("GL_Elevation").Value) Then
         sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("GL_Elevation").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "GL_Elevation") & ")"
         DataValueText sTxt, vbTable.Cell(lRowData + 4, 4).Range
      Else
         DataValueText "", vbTable.Cell(lRowData + 4, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Water_Depth").Value) Then
         sTxt = Format(cu.getX("Well_Table", "Water_Depth", rsWell.Fields("Water_Depth").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Water_Depth") & ")"
         DataValueText sTxt, vbTable.Cell(lRowData + 5, 4).Range
      End If
      'DataValueText "", vbTable.Cell(8, 4).Range
      'DataValueText "", vbTable.Cell(9, 4).Range

exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   'ReleaseObject rs
   ReleaseObject cu
   ReleaseObject rsWell
   ReleaseObject oLayer
   ReleaseObject oComp
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub ParticipatingInterests(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub ParticipatingInterests(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long, lRowData As Long
Dim oPartInterest As CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sCurrWellType As String
Dim bNoData As Boolean

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL

   Set oPartInterest = stdFuncs.CReportObjects("Participating_Interests")
   
   sSQL = " SELECT WellType,Partner, Block_Interest, Participating_Interest "
   sSQL = sSQL & " FROM Well_Partner_Table, tblSidetrack"
   'sSQL = sSQL & " WHERE  HoleID = " & SqlChar(g_HoleID)
   sSQL = sSQL & " WHERE  tblSidetrack.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND  tblSidetrack.HoleID = Well_Partner_Table.HoleID"
   'sSQL = sSQL & " GROUP BY WellType,partner "
   'sSQL = sSQL & " ORDER BY ko_depth,Partner" 'Participating_Interest DESC"
   sSQL = sSQL & " ORDER BY ko_depth, Participating_Interest DESC"
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   With vbSection.PageSetup
      sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oPartInterest.WidthPct / 100)
   End With
   
   If oPartInterest.ShowHeading Then
      CreateHeading oPartInterest.HeadingCaption, iLevel, sngSectionWidth
   End If
   
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
''      Set vbFrame = vbSection.Range.Frames.Add(vbRange)
'
'
''      Set vbBookmark = .ActiveDocument.Bookmarks.Add("ParticipatingInterests", vbRange)
''      vbBookmark.Range.InsertAfter "Participating Interests:" & vbCrLf
'
''      vbRange.End = vbRange.Start
''      Set vbTable = vbBookmark.Range.Tables.Add(vbRange, NumRows:=1, NumColumns:=1)
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   lRow = 1
'   'Set vbRange = vbFrame.Range
'   'vbRange.Start = vbRange.End
'   'Set vbTable = vbFrame.Range.Tables.Add(vbRange, 1, 1)
'   'vbTable.Cell(lRow, 1).Width = (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin) / 2
'   vbTable.Cell(lRow, 1).Width = sngSectionWidth
'
'   'SectionHeaderText CHDR_PARTICIPATING_INTERESTS, vbTable.Cell(lRow, 1).Range, iLevel
'   SectionHeaderText oPartInterest.HeadingCaption, vbTable.Cell(lRow, 1).Range, iLevel
'   Border vbTable.Cell(lRow, 1).Range
   
   'vbTable.AutoFormat wdTableFormatColorful2
   
   'Set vbRange = vbTable.Range
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
   lRow = 1 'lRow + 1
   
   Set oLayer = oPartInterest.CLayers(1) '"Layer1")
   With vbTable
      '.Cell(lRow, 1).Width = sngSectionWidth * 0.6
      '.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents("JVP").WidthPct / 100)
      .Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100) '"Column1").WidthPct / 100)
      .Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
      .Cell(lRow, 3).Width = sngSectionWidth - .Cell(lRow, 1).Width - .Cell(lRow, 2).Width
   End With
   'vbFrame.WidthRule = wdFrameAuto
   'vbFrame.HeightRule = wdFrameAuto
   
   'Border the headers
   vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
   vbRange.End = vbTable.Cell(lRow, 3).Range.End
   'Border vbRange
   
   
   DataHeaderText "Joint Venture Partner", vbTable.Cell(lRow, 1).Range
   'DataHeaderText oLayer.CComponents("JVP").ComponentName, vbTable.Cell(lRow, 1).Range
   
   'vbTable.Rows(2).Cells(2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
   DataHeaderText "Block Interest %", vbTable.Cell(lRow, 2).Range
   DataHeaderText "Participant Interest %", vbTable.Cell(lRow, 3).Range
   'DataHeaderText oLayer.CComponents("Pct").ComponentName, vbTable.Cell(lRow, 2).Range
   
   lRowData = 1
Dim dblVal_Block As Double
Dim dblVal_Part As Double
Dim iMaxBlock As Integer
Dim iMaxPart As Integer
Dim sFmtBlock As String
Dim sFmtPart As String

   iMaxBlock = 3
   iMaxPart = 3
   
   If Not rs.EOF Then
      rs.MoveFirst
      Do While Not rs.EOF
         If Not IsNull(rs.Fields("Block_Interest").Value) Then
            dblVal_Block = rs.Fields("Block_Interest").Value
            If (InStr(1, StrReverse(CStr(dblVal_Block)), ".") - 1) > iMaxBlock Then
               iMaxBlock = InStr(1, StrReverse(CStr(dblVal_Block)), ".") - 1
            End If
         End If
         If Not IsNull(rs.Fields("Participating_Interest").Value) Then
            dblVal_Part = rs.Fields("Participating_Interest").Value
            If (InStr(1, StrReverse(CStr(dblVal_Part)), ".") - 1) > iMaxPart Then
               iMaxPart = InStr(1, StrReverse(CStr(dblVal_Part)), ".") - 1
            End If
         End If
         rs.MoveNext
      Loop
   Else
      bNoData = True
   End If
   
   sFmtBlock = "0." & String$(iMaxBlock, "0")
   sFmtPart = "0." & String$(iMaxPart, "0")
   
   If Not bNoData Then
      rs.MoveFirst
   Else
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      DataValueText "No Data available", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
   End If
   
   Do While Not rs.EOF
      
      If rs.Fields("WellType").Value <> sCurrWellType Then
         sCurrWellType = rs.Fields("WellType").Value
         If UCase(sCurrWellType) <> "MAIN" Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
            lRow = lRow + 1
            vbTable.Cell(lRow, 1).Width = sngSectionWidth
            DataHeaderText sCurrWellType, vbTable.Cell(lRow, 1).Range
         End If
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
      lRow = lRow + 1
      With vbTable
         .Cell(lRow, 1).Width = .Cell(lRowData, 1).Width
         .Cell(lRow, 2).Width = .Cell(lRowData, 2).Width
         .Cell(lRow, 3).Width = .Cell(lRowData, 3).Width
         
         If Not IsNull(rs.Fields("Partner").Value) Then
            DataValueText rs.Fields("Partner").Value, .Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Block_Interest").Value) Then
            DataValueText Format(rs.Fields("Block_Interest").Value, sFmtBlock), .Cell(lRow, 2).Range
            .Cell(lRow, 2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         If Not IsNull(rs.Fields("Participating_Interest").Value) Then
            DataValueText Format(rs.Fields("Participating_Interest").Value, sFmtPart), .Cell(lRow, 3).Range
            .Cell(lRow, 3).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         rs.MoveNext
      End With
   Loop

   'Border the data
   vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange

exit_sub:
   ReleaseObject vbSection
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject rs
   ReleaseObject oPartInterest
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub PrimaryDates(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub PrimaryDates(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim lCol As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRowData As Long
Dim lLayer As Long

On Error GoTo 0
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL

   Set oRptObject = stdFuncs.CReportObjects("Primary_Dates")

   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   With vbSection.PageSetup
      sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
   End With
   
   If oRptObject.ShowHeading Then
      CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
   End If
   
   lRow = 0
   lRowData = lRow + 1
   
'   Set vbRange = vbTable.Range
'   vbRange.Start = vbRange.End
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 4, 2)
'
'   Set oLayer = oPartInterest.CLayers("Layer1")
'
'   vbTable.Rows(2).Cells(1).Width = sngSectionWidth * (oLayer.CComponents("Column1").WidthPct / 100)
'   vbTable.Rows(2).Cells(2).Width = sngSectionWidth - vbTable.Rows(2).Cells(1).Width
'   vbTable.Rows(3).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
'   vbTable.Rows(3).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
'   vbTable.Rows(4).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
'   vbTable.Rows(4).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
'   vbTable.Rows(5).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
'   vbTable.Rows(5).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
   
   For Each oLayer In oRptObject.CLayers
      If Not (vbTable Is Nothing) Then
         Set vbRange = vbTable.Range
      Else
         Set vbRange = vbSection.Range
      End If
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)
      lRow = lRow + 1
      
      lCol = 0
      sngRowWidth = 0
      For Each oComp In oLayer.CComponents
         lCol = lCol + 1
         If lCol <> oLayer.CComponents.Count Then
            vbTable.Cell(lRow, lCol).Width = sngSectionWidth * (oComp.WidthPct / 100)
            sngRowWidth = sngRowWidth + vbTable.Cell(lRow, lCol).Width
         Else
            vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
         End If
      Next
      
   Next
   
   'Border the data
   vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange
   
   DataHeaderText "Date Rig On Contract:", vbTable.Cell(lRowData, 1).Range
   DataHeaderText "Date Rig On Location:", vbTable.Cell(lRowData + 1, 1).Range
   DataHeaderText "Date Rig Released:", vbTable.Cell(lRowData + 2, 1).Range
   DataHeaderText "Date Rig Off Contract:", vbTable.Cell(lRowData + 3, 1).Range
   
   sSQL = "SELECT DateOnContract, Date_on_Location, Date_Finished, DateOffContract"
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("DateOnContract").Value) Then
            DataValueText Format(rs.Fields("DateOnContract").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(lRowData, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRowData, 2).Range
         End If
         If Not IsNull(rs.Fields("Date_on_Location").Value) Then
            DataValueText Format(rs.Fields("Date_on_Location").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(lRowData + 1, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRowData + 1, 2).Range
         End If
         If Not IsNull(rs.Fields("Date_Finished").Value) Then
            DataValueText Format(rs.Fields("Date_Finished").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(lRowData + 2, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRowData + 2, 2).Range
         End If
         If Not IsNull(rs.Fields("DateOffContract").Value) Then
            DataValueText Format(rs.Fields("DateOffContract").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(lRowData + 3, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRowData + 3, 2).Range
         End If
      Else
         DataValueText "", vbTable.Cell(lRowData, 2).Range
         DataValueText "", vbTable.Cell(lRowData + 1, 2).Range
         DataValueText "", vbTable.Cell(lRowData + 2, 2).Range
         DataValueText "", vbTable.Cell(lRowData + 3, 2).Range
      End If
   Else
      DataValueText "", vbTable.Cell(lRowData, 2).Range
      DataValueText "", vbTable.Cell(lRowData + 1, 2).Range
      DataValueText "", vbTable.Cell(lRowData + 2, 2).Range
      DataValueText "", vbTable.Cell(lRowData + 3, 2).Range
   End If
   
End Sub


#If EarlyBind Then
   Public Sub WellSectionDates(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub WellSectionDates(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim bNoData As Boolean
Dim bMainSection As Boolean

   On Error GoTo err_handler

   bNoData = False
   bMainSection = True
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Well_Section_Dates")
   
   sSQL = "SELECT Spud_Date,Date_TD_Reached, Sidetrack, WellType, ko_date, td_datetime "
   sSQL = sSQL & " FROM  Well_Table, tblSidetrack "
   sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlGUID(g_WellID)
   sSQL = sSQL & " AND Well_Table.Seq = tblSidetrack.WellID"
   sSQL = sSQL & " ORDER BY ko_depth "
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
      
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   With vbSection.PageSetup
      sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
   End With
   
   If oRptObject.ShowHeading Then
      CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
   End If
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
   
   lRow = 1
   
   Set oLayer = oRptObject.CLayers(1)
   
   'vbTable.Rows(2).Cells(1).Width = vbTable.Rows(1).Cells(1).Width * 0.5
   'vbTable.Rows(2).Cells(2).Width = vbTable.Rows(1).Cells(1).Width - vbTable.Rows(2).Cells(1).Width
   vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
   vbTable.Cell(lRow, 2).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width
   
   
   DataHeaderText "Spud Date / Kick Off Date and Time", vbTable.Cell(lRow, 1).Range
   DataHeaderText "Date / Time TD Reached", vbTable.Cell(lRow, 2).Range
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         Do While Not rs.EOF
            
            If rs.Fields("Sidetrack").Value <> 0 Then
               bMainSection = False
            Else
               bMainSection = True
            End If
            
            If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               lRow = lRow + 1
               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               DataHeaderText rs.Fields("WellType").Value, vbTable.Cell(lRow, 1).Range
               vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
            
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
            lRow = lRow + 1
            vbTable.Cell(lRow, 1).Width = vbTable.Cell(1, 1).Width
            vbTable.Cell(lRow, 2).Width = vbTable.Cell(1, 2).Width
            
            sTxt = ""
            If bMainSection Then
               If Not IsNull(rs.Fields("Spud_Date").Value) Then
                  sTxt = Format(rs.Fields("Spud_Date").Value, "dd-Mmm-yyyy HH:mm")
               End If
            Else
               If Not IsNull(rs.Fields("ko_Date").Value) Then
                  sTxt = Format(rs.Fields("ko_Date").Value, "dd-Mmm-yyyy HH:mm")
               End If
            End If
            DataValueText sTxt, vbTable.Cell(lRow, 1).Range
            vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
            
            sTxt = ""
            If bMainSection Then
               If Not IsNull(rs.Fields("Date_TD_Reached").Value) Then
                  sTxt = Format(rs.Fields("Date_TD_Reached").Value, "dd-Mmm-yyyy HH:mm")
               End If
            Else
               If Not IsNull(rs.Fields("td_datetime").Value) Then
                  sTxt = Format(rs.Fields("td_datetime").Value, "dd-Mmm-yyyy HH:mm")
               End If
            End If
            DataValueText sTxt, vbTable.Cell(lRow, 2).Range
            
            rs.MoveNext
         Loop
      Else
         'DataValueText "", vbTable.Cell(lRow + 1, 1).Range
         'DataValueText "", vbTable.Cell(lRow + 1, 2).Range
      End If
   Else
      'DataValueText "", vbTable.Cell(lRow + 1, 1).Range
      'DataValueText "", vbTable.Cell(lRow + 1, 2).Range
      bNoData = True
   End If
      
   If bNoData = True Then
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      DataValueText "No Data available", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
   End If
   
   'Border the data
   vbRange.Start = vbTable.Cell(1, 1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange
   
exit_sub:
   Exit Sub

err_handler:
   MsgBox "Unexpected Error: " & Err.number & vbCrLf & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub WellStatus(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub WellStatus(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim rsStatus As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim lCol As Long
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRowData As Long
Dim lLayer As Long
Dim bNoData As Boolean
Dim bMainSection As Boolean

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL

   Set oRptObject = stdFuncs.CReportObjects("Well_Status")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
      sSQL = "SELECT Class_Name AS Status "
      sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS "
      sSQL = sSQL & " FROM  Well_Table, LU_Well_Classification "
      sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
      sSQL = sSQL & " AND Well_Table.StatusID = LU_Well_Classification.WellClassID (+) "
   Else
      'sSQL = "SELECT Class_Name AS Status, "
      'sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS "
      'sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
      '   & " WHERE Seq = " & SqlGUID(g_WellID)
      sSQL = "SELECT Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS, Well_Table.StatusID WellStatus, "
      sSQL = sSQL & "    WellType,Sidetrack,tblSidetrack.StatusID SideStatus, Planned_TD_MDRT, Planned_TD_TVDSS, PostDrill_TD_MDRT, PostDrill_TD_TVDSS, td_loggermd"
      sSQL = sSQL & " FROM  Well_Table, tblSidetrack "
      sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlGUID(g_WellID)
      sSQL = sSQL & " AND Well_Table.Seq = tblSidetrack.WellID"
      sSQL = sSQL & " ORDER BY Sidetrack, ko_depth"
   End If
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
      

   'Status
   '=======
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   With vbSection.PageSetup
      sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
   End With
   
   If oRptObject.ShowHeading Then
      CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
   End If
   
   lRow = 0
   lRowData = lRow + 1
      
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         Do While Not rs.EOF
            
            If rs.Fields("Sidetrack").Value <> 0 Then
               bMainSection = False
            Else
               bMainSection = True
            End If
            
            'Sidetrack name
            If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
               If Not (vbTable Is Nothing) Then
                  Set vbRange = vbTable.Range
               Else
                  Set vbRange = vbSection.Range
               End If
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               lRow = lRow + 1
               lRowData = lRow + 1
               vbTable.Cell(lRow, 1).Width = sngSectionWidth

               DataHeaderText rs.Fields("WellType").Value, vbTable.Cell(lRow, 1).Range
               'vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
            
            For Each oLayer In oRptObject.CLayers
               If Not (vbTable Is Nothing) Then
                  Set vbRange = vbTable.Range
               Else
                  Set vbRange = vbSection.Range
               End If
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)
               lRow = lRow + 1
               
               lCol = 0
               sngRowWidth = 0
               For Each oComp In oLayer.CComponents
                  lCol = lCol + 1
                  If lCol <> oLayer.CComponents.Count Then
                     vbTable.Cell(lRow, lCol).Width = sngSectionWidth * (oComp.WidthPct / 100)
                     sngRowWidth = sngRowWidth + vbTable.Cell(lRow, lCol).Width
                  Else
                     vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
                  End If
               Next
               
            Next  'For Each oLayer In oRptObject.CLayers
            
            DataHeaderText "Current Status", vbTable.Cell(lRowData, 1).Range
            vbTable.Cell(lRowData, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
            DataHeaderText "Pre-Drill TD", vbTable.Cell(lRowData + 1, 1).Range
            vbTable.Cell(lRowData + 1, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
            DataHeaderText "Post-Drill TD", vbTable.Cell(lRowData + 2, 1).Range
            vbTable.Cell(lRowData + 2, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
      
            
            'DataValueText "StatusID", vbTable.Cell(2, 2).Range
            sTxt = ""
            If bMainSection Then
               If Not IsNull(rs.Fields("WellStatus").Value) Then
                  sTxt = GetStatus(rs.Fields("WellStatus").Value)
               End If
            Else
               If Not IsNull(rs.Fields("SideStatus").Value) Then
                  sTxt = GetStatus(rs.Fields("SideStatus").Value)
               End If
            End If
            DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
            
            sTxt = ""
            If bMainSection Then
               If Not IsNull(rs.Fields("Planned_TD").Value) Then
                  sTxt = Format(cu.getX("Well_Table", "Planned_TD", rs.Fields("Planned_TD").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("Well_Table", "Planned_TD") & " MDRT"
                  If Not IsNull(rs.Fields("Planned_TVDSS").Value) Then
                     sTxt = sTxt & " (" & Format(cu.getX("Well_Table", "Planned_TVDSS", rs.Fields("Planned_TVDSS").Value), "0.0")
                     sTxt = sTxt & " " & cu.Label("Well_Table", "Planned_TVDSS") & " TVD" & g_ElevationCode
                     sTxt = sTxt & ")"
                  End If
               End If
            Else
               If Not IsNull(rs.Fields("Planned_TD_MDRT").Value) Then
                  sTxt = Format(cu.getX("tblSidetrack", "Planned_TD_MDRT", rs.Fields("Planned_TD_MDRT").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("tblSidetrack", "Planned_TD_MDRT") & " MDRT"
                  If Not IsNull(rs.Fields("Planned_TD_TVDSS").Value) Then
                     sTxt = sTxt & " (" & Format(cu.getX("tblSidetrack", "Planned_TD_TVDSS", rs.Fields("Planned_TD_TVDSS").Value), "0.0")
                     sTxt = sTxt & " " & cu.Label("tblSidetrack", "Planned_TD_TVDSS") & " TVD" & g_ElevationCode
                     sTxt = sTxt & ")"
                  End If
               End If
            End If
            DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
            'DataValueText "Planned_TD" & "Planned_TVDSS", vbTable.Cell(3, 2).Range
            'DataValueText "Post_Drill_TD" & "Post_Drill_TVDSS", vbTable.Cell(4, 2).Range
            
            sTxt = ""
            If bMainSection Then
               If Not IsNull(rs.Fields("Post_Drill_TD").Value) Then
                  sTxt = Format(cu.getX("Well_Table", "Post_Drill_TD", rs.Fields("Post_Drill_TD").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("Well_Table", "Post_Drill_TD") & " MDRT"
                  If Not IsNull(rs.Fields("Post_Drill_TVDSS").Value) Then
                     sTxt = sTxt & " (" & Format(cu.getX("Well_Table", "Post_Drill_TVDSS", rs.Fields("Post_Drill_TVDSS").Value), "0.0")
                     sTxt = sTxt & " " & cu.Label("Well_Table", "Post_Drill_TVDSS") & " TVD" & g_ElevationCode
                     sTxt = sTxt & ")"
                  End If
               End If
            Else
               If Not IsNull(rs.Fields("PostDrill_TD_MDRT").Value) Then
                  sTxt = Format(cu.getX("tblSidetrack", "PostDrill_TD_MDRT", rs.Fields("PostDrill_TD_MDRT").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("tblSidetrack", "PostDrill_TD_MDRT") & " MDRT"
                  If Not IsNull(rs.Fields("Post_Drill_TVDSS").Value) Then
                     sTxt = sTxt & " (" & Format(cu.getX("tblSidetrack", "PostDrill_TD_TVDSS", rs.Fields("PostDrill_TD_TVDSS").Value), "0.0")
                     sTxt = sTxt & " " & cu.Label("tblSidetrack", "PostDrill_TD_TVDSS") & " TVD" & g_ElevationCode
                     sTxt = sTxt & ")"
                  End If
               End If
            End If
            DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

            lRowData = lRow + 1
            
            rs.MoveNext
         Loop
      Else
         bNoData = True
      End If
   Else
      bNoData = True
   End If
         
         
   If bNoData Then
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      DataValueText "No Data available", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
   End If
         
   'Border the data
   vbRange.Start = vbTable.Cell(1, 1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange
         
exit_sub:
   ReleaseObject vbTable
   ReleaseObject oLayer
   ReleaseObject oComp
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject rs
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
         
End Sub


#If EarlyBind Then
   Public Sub CasingSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub CasingSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sParentFilter As String
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sCurrWellType As String
Dim lRowData As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Casing_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      ' Get all of the casings for this well
      sSQL = "SELECT WellType,WCAuto, Well_Casing_Table.HoleID, Well_Casing_Table.Seq, String, Shoe, Weight, Casing_ID, " _
        & " Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
        & " Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
        & " Test_Depth, TestDateTime, CsgSetDateTime" _
        & " FROM Well_Casing_Table, tblSidetrack "
      'sSQL = sSQL & " WHERE HoleID = " & SqlGUID(g_HoleID)
      sSQL = sSQL & " WHERE tblSidetrack.WellID = " & SqlGUID(g_WellID)
      sSQL = sSQL & " AND tblSidetrack.HoleID = Well_Casing_Table.HoleID"
      sSQL = sSQL & " AND ((Well_Casing_Table.Open_Hole IS NULL)"
      sSQL = sSQL & "   OR (Well_Casing_Table.Open_Hole = 0))"
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
'      If UBound(ParentHoles, 2) > 0 Then
'          For lVar = 1 To UBound(ParentHoles, 2)
'              If Not IsNull(ParentHoles(2, lVar)) Then
'                  sParentFilter = sParentFilter _
'                      & " OR (Well_Casing_Table.HoleID = " & SqlGUID(ParentHoles(1, lVar)) _
'                      & " AND Well_Casing_Table.Shoe <= " _
'                      & ParentHoles(2, lVar) & ") "
'              End If
'          Next lVar
'      End If
      sSQL = sSQL & sParentFilter & " ORDER BY ko_depth,Well_Casing_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
'      Set vbRange = vbSection.Range
'      vbRange.Start = vbRange.End
      
      'Set vbTable = Nothing
      'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      'lRow = 1
      'vbTable.Cell(lRow, 1).Width = sngSectionWidth
      '
      ''SectionHeaderText CHDR_CASING_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      'SectionHeaderText oRptObject.HeadingCaption, vbTable.Cell(1, 1).Range, iLevel
      'Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbSection.Range 'vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 3)
      lRow = 1
      
      Set oLayer = oRptObject.CLayers(1)
      
      With vbTable
         .Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         .Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         .Cell(lRow, 3).Width = sngSectionWidth - .Cell(lRow, 1).Width - .Cell(lRow, 2).Width
         .Cell(lRow + 1, 1).Width = .Cell(lRow, 1).Width
         .Cell(lRow + 1, 2).Width = .Cell(lRow, 2).Width
         .Cell(lRow + 1, 3).Width = .Cell(lRow, 3).Width
      End With
      
      DataHeaderText "Casing String", vbTable.Cell(lRow, 1).Range
      DataHeaderText "MDRT", vbTable.Cell(lRow, 2).Range
      DataHeaderText "TVDRT", vbTable.Cell(lRow, 3).Range
      
      DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe") & ")", vbTable.Cell(lRow + 1, 2).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe_Depth_TVDRT") & ")", vbTable.Cell(lRow + 1, 3).Range
      
      lRowData = lRow
      lRow = lRow + 1
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
         lRow = lRow + 1
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         DataValueText "No Data available", vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
      End If
      
      Do While Not rs.EOF
         
         If rs.Fields("WellType").Value <> sCurrWellType Then
            sCurrWellType = rs.Fields("WellType").Value
            If UCase(sCurrWellType) <> "MAIN" Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               lRow = lRow + 1
               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               DataHeaderText sCurrWellType, vbTable.Cell(lRow, 1).Range
               vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
         End If
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
         lRow = lRow + 1
         
         'Size the columns
         vbTable.Rows(lRow).Cells(1).Width = vbTable.Rows(lRowData).Cells(1).Width
         vbTable.Rows(lRow).Cells(2).Width = vbTable.Rows(lRowData).Cells(2).Width
         vbTable.Rows(lRow).Cells(3).Width = vbTable.Rows(lRowData).Cells(3).Width
         
         If Not IsNull(rs.Fields("String").Value) Then
            DataValueText rs.Fields("String").Value, vbTable.Cell(lRow, 1).Range
            vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
         End If
         If Not IsNull(rs.Fields("Shoe").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Shoe", rs.Fields("Shoe").Value), "0.0"), vbTable.Cell(lRow, 2).Range
            vbTable.Cell(lRow, 2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         If Not IsNull(rs.Fields("Shoe_Depth_TVDRT").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Shoe_Depth_TVDRT", rs.Fields("Shoe_Depth_TVDRT").Value), "0.0"), vbTable.Cell(lRow, 3).Range
            vbTable.Cell(lRow, 3).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         rs.MoveNext
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
exit_sub:
   ReleaseObject vbSection
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject rs
   ReleaseObject cu
   ReleaseObject oRptObject
   Exit Sub

err_handler:
   'RaiseEvent stdFuncs.PassError(30, "Hi")
   Resume exit_sub
   Resume Next
End Sub


#If EarlyBind Then
   Public Sub HoleSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub HoleSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sParentFilter As String
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sCurrWellType As String
Dim lRowData As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Hole_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      ' Get all of the casings for this well
      sSQL = "SELECT WellType,WCAuto, Well_Casing_Table.HoleID, Well_Casing_Table.Seq, String, Shoe, Weight, Casing_ID, " _
        & " Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
        & " Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
        & " Test_Depth, TestDateTime, CsgSetDateTime" _
        & " FROM Well_Casing_Table,tblSidetrack "
        '& " WHERE HoleID = " & SqlGUID(g_HoleID)
      sSQL = sSQL & " WHERE tblSidetrack.WellID = " & SqlGUID(g_WellID)
      sSQL = sSQL & " AND tblSidetrack.HoleID = Well_Casing_Table.HoleID"
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
'      If UBound(ParentHoles, 2) > 0 Then
'          For lVar = 1 To UBound(ParentHoles, 2)
'              If Not IsNull(ParentHoles(2, lVar)) Then
'                  sParentFilter = sParentFilter _
'                      & " OR (Well_Casing_Table.HoleID = " & SqlGUID(ParentHoles(1, lVar)) _
'                      & " AND Well_Casing_Table.Shoe <= " _
'                      & ParentHoles(2, lVar) & ") "
'              End If
'          Next lVar
'      End If
      sSQL = sSQL & sParentFilter & " ORDER BY ko_depth,Well_Casing_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      'lRow = 1
      'With vbSection.PageSetup
      '   sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      'End With
      'vbTable.Cell(lRow, 1).Width = sngSectionWidth
      '
      'SectionHeaderText oRptObject.HeadingCaption, vbTable.Cell(1, 1).Range, iLevel 'CHDR_HOLE_SUMMARY
      'Border vbTable.Cell(1, 1).Range
      
      
      Set vbRange = vbSection.Range 'vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 3)
      lRow = 1
      
      Set oLayer = oRptObject.CLayers(1)
      
      vbTable.Rows(lRow).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      vbTable.Rows(lRow).Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
      vbTable.Rows(lRow).Cells(3).Width = sngSectionWidth - vbTable.Rows(lRow).Cells(1).Width - vbTable.Rows(lRow).Cells(2).Width
      vbTable.Rows(lRow + 1).Cells(1).Width = vbTable.Rows(lRow).Cells(1).Width
      vbTable.Rows(lRow + 1).Cells(2).Width = vbTable.Rows(lRow).Cells(2).Width
      vbTable.Rows(lRow + 1).Cells(3).Width = vbTable.Rows(lRow).Cells(3).Width
      
      DataHeaderText "Hole Size", vbTable.Cell(lRow, 1).Range
      DataHeaderText "Total Depth MDRT", vbTable.Cell(lRow, 2).Range
      DataHeaderText "Total Depth TVDRT", vbTable.Cell(lRow, 3).Range
      
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Size") & ")", vbTable.Cell(lRow + 1, 1).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Depth") & ")", vbTable.Cell(lRow + 1, 2).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Depth_TVDRT") & ")", vbTable.Cell(lRow + 1, 3).Range
      
      lRowData = lRow
      lRow = lRow + 1
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
         lRow = lRow + 1
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         DataValueText "No Data available", vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
      End If
      
      Do While Not rs.EOF
         
         If rs.Fields("WellType").Value <> sCurrWellType Then
            sCurrWellType = rs.Fields("WellType").Value
            If UCase(sCurrWellType) <> "MAIN" Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               lRow = lRow + 1
               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               DataHeaderText sCurrWellType, vbTable.Cell(lRow, 1).Range
               vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
         End If
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
         lRow = lRow + 1
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRowData, 1).Width
         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRowData, 2).Width
         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRowData, 3).Width
         
         If Not IsNull(rs.Fields("Hole_Size").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Size", rs.Fields("Hole_Size").Value), "0.000"), vbTable.Cell(lRow, 1).Range
            vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.2)
         End If
         If Not IsNull(rs.Fields("Hole_Depth").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Depth", rs.Fields("Hole_Depth").Value), "0.0"), vbTable.Cell(lRow, 2).Range
            vbTable.Cell(lRow, 2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         If Not IsNull(rs.Fields("Hole_Depth_TVDRT").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Depth_TVDRT", rs.Fields("Hole_Depth_TVDRT").Value), "0.0"), vbTable.Cell(lRow, 3).Range
            vbTable.Cell(lRow, 3).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         rs.MoveNext
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
exit_sub:
   Exit Sub

err_handler:
   'RaiseEvent stdFuncs.PassError(30, "Hi")
   Resume exit_sub
   Resume Next
End Sub


#If EarlyBind Then
   Public Sub WellCompletionDetails(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub WellCompletionDetails(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sParentFilter As String
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Well_Completion_Details")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      sSQL = "SELECT PTAuto, HoleID, Seq, Plug_Number, Bottom, Top_Plug, Comments " _
         & "FROM Well_Abandonment_Plug_Table " _
         & "WHERE HoleId = " & SqlGUID(g_HoleID) _
         & "ORDER BY Seq ASC"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      
'      Set vbTable = Nothing
'      Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
'      vbTable.cell(lRow, 1).Width = sngSectionWidth
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
'      Set vbRange = vbTable.range
'      vbRange.start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 4)
      
      Set oLayer = oRptObject.CLayers(1)
      
      lRow = 1
      
      vbTable.Rows(lRow).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      vbTable.Rows(lRow).Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
      vbTable.Rows(lRow).Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
      vbTable.Rows(lRow).Cells(4).Width = sngSectionWidth - vbTable.Rows(lRow).Cells(1).Width - vbTable.Rows(lRow).Cells(2).Width - vbTable.Rows(lRow).Cells(3).Width
      
      DataHeaderText "Plug #", vbTable.Cell(lRow, 1).Range
      DataHeaderText "From", vbTable.Cell(lRow, 2).Range
      DataHeaderText "To", vbTable.Cell(lRow, 3).Range
      DataHeaderText "Comments", vbTable.Cell(lRow, 4).Range
      
      lRow = lRow + 1
      vbTable.Rows(lRow).Cells(1).Width = vbTable.Rows(lRow - 1).Cells(1).Width
      vbTable.Rows(lRow).Cells(2).Width = vbTable.Rows(lRow - 1).Cells(2).Width
      vbTable.Rows(lRow).Cells(3).Width = vbTable.Rows(lRow - 1).Cells(3).Width
      vbTable.Rows(lRow).Cells(4).Width = vbTable.Rows(lRow - 1).Cells(4).Width
      
      
      DataHeaderText "", vbTable.Cell(lRow, 1).Range
      DataHeaderText "(" & cu.Label("Well_Abandonment_Plug_Table", "Top_Plug") & ")", vbTable.Cell(lRow, 2).Range
      DataHeaderText "(" & cu.Label("Well_Abandonment_Plug_Table", "Bottom") & ")", vbTable.Cell(lRow, 3).Range
      DataHeaderText "", vbTable.Cell(lRow, 4).Range
      
      lRow = lRow + 1
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
         
         'Size the columns
         vbTable.Rows(lRow).Cells(1).Width = vbTable.Rows(lRow - 1).Cells(1).Width
         vbTable.Rows(lRow).Cells(2).Width = vbTable.Rows(lRow - 1).Cells(2).Width
         vbTable.Rows(lRow).Cells(3).Width = vbTable.Rows(lRow - 1).Cells(3).Width
         vbTable.Rows(lRow).Cells(4).Width = vbTable.Rows(lRow - 1).Cells(4).Width
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
         
         'Size the columns
         vbTable.Rows(lRow).Cells(1).Width = vbTable.Rows(lRow - 1).Cells(1).Width
         vbTable.Rows(lRow).Cells(2).Width = vbTable.Rows(lRow - 1).Cells(2).Width
         vbTable.Rows(lRow).Cells(3).Width = vbTable.Rows(lRow - 1).Cells(3).Width
         vbTable.Rows(lRow).Cells(4).Width = vbTable.Rows(lRow - 1).Cells(4).Width
         
         If Not IsNull(rs.Fields("Plug_Number").Value) Then
            DataValueText rs.Fields("Plug_Number").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Top_Plug").Value) Then
            DataValueText Format(cu.getX("Well_Abandonment_Plug_Table", "Top_Plug", rs.Fields("Top_Plug").Value), "0.00"), vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Bottom").Value) Then
            DataValueText Format(cu.getX("Well_Abandonment_Plug_Table", "Bottom", rs.Fields("Bottom").Value), "0.00"), vbTable.Cell(lRow, 3).Range
         End If
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 4).Range
         End If
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub FormationTops(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub FormationTops(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sParentFilter As String
Dim lvar As Long
Dim bUseThicknessTVT As Boolean
Dim sRigRTAboveDatum As Single
Dim sCurrHoleID As String
Dim lRowData As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Formation_Tops")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   sRigRTAboveDatum = 0
   
   sSQL = "SELECT Rig_RT_Above_Datum FROM  Well_Table WHERE Seq=" & SqlGUID(g_WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   If Not rs.EOF Then
      If Not IsNull(rs.Fields("Rig_RT_above_Datum").Value) Then
         sRigRTAboveDatum = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.Fields("Rig_RT_above_Datum").Value)
      End If
   End If
      
   bUseThicknessTVT = False
   
   Set rs = New ADODB.Recordset
   sSQL = "SELECT FormationThicknessTVT FROM tblAdmin "
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If rs.Fields("FormationThicknessTVT").Value <> 0 Then
            bUseThicknessTVT = True
         End If
      End If
   End If
      
'      sSQL = "SELECT FTAuto, HoleId, Seq, " _
         & " Depth_Prognosis_MD, Depth_Prognosis_TVD, " _
         & " Actual_Prognosis_MD , Actual_Prognosis_TVD, ThicknessTVT, " _
         & " ThicknessMD, Picks_Based_On, Well_Formation_Tops_Table.Comments, Formation_Name, UserSetName " _
         & " FROM Well_Formation_Tops_Table, LU_Formations, LU_UserSet " _
         & " WHERE HoleId = " & SqlGUID(g_HoleID) _
         & " AND Well_Formation_Tops_Table.UserSetID = " & g_UserSet _
         & " AND Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID"
'      sSQL = sSQL & " AND Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID"
'      sSQL = sSQL & " AND Actual_Prognosis_MD <> 0 "
'      sSQL = sSQL & " AND Actual_Prognosis_MD IS NOT NULL "
  
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
'      If UBound(ParentHoles, 2) > 0 Then
'         For lVar = 1 To UBound(ParentHoles, 2)
'            If Not IsNull(ParentHoles(2, lVar)) Then
'               sParentFilter = sParentFilter _
'                  & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, lVar)) _
'                  & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ParentHoles(2, lVar)) _
'                  & "   OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ParentHoles(2, lVar)) _
'                  & " ) AND Well_Formation_Tops_Table.UserSetID = " & Cur_UserSet
'               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID "
'               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID "
'
'               sParentFilter = sParentFilter & ")"
'            End If
'         Next
'      End If
    
'      sSQL = sSQL & sParentFilter & " ORDER BY Seq"
      
'Just grab everything
'=====================

sSQL = "SELECT Well_Table.Rig_RT_above_Datum, tblSideTrack.WellID, tblSideTrack.HoleID, tblSideTrack.WellType, "
sSQL = sSQL & " tblAdmin.FormationThicknessTVT, Well_Formation_Tops_Table.Seq, Well_Formation_Tops_Table.Actual_Prognosis_MD, "
sSQL = sSQL & " Well_Formation_Tops_Table.Actual_Prognosis_TVD, Well_Formation_Tops_Table.ThicknessTVT, "
sSQL = sSQL & " Well_Formation_Tops_Table.ThicknessMD, Well_Formation_Tops_Table.Comments, LU_Formations.Formation_Name, "
sSQL = sSQL & " LU_UserSet.UserSetName "
sSQL = sSQL & " FROM "
sSQL = sSQL & "     ((((Well_Table Well_Table INNER JOIN tblSideTrack tblSideTrack ON"
sSQL = sSQL & "         Well_Table.Seq = tblSideTrack.WellID)"
sSQL = sSQL & "     INNER JOIN tblAdmin tblAdmin ON"
sSQL = sSQL & "         Well_Table.DataSourceID = tblAdmin.SiteID)"
sSQL = sSQL & "     INNER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON"
sSQL = sSQL & "         tblSideTrack.HoleID = Well_Formation_Tops_Table.HoleId)"
sSQL = sSQL & "     INNER JOIN LU_Formations LU_Formations ON"
sSQL = sSQL & "         Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID)"
sSQL = sSQL & "     INNER JOIN LU_UserSet LU_UserSet ON"
sSQL = sSQL & "         Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID"
sSQL = sSQL & " WHERE "
sSQL = sSQL & "     tblSideTrack.WellID = " & SqlGUID(g_WellID)
'sSQL = sSQL & " AND LU_UserSet.UserSetName = " & sqlchar("Wellsite Geologists")
sSQL = sSQL & " AND LU_UserSet.UserSetID = " & g_UserSet
'sSQL = sSQL & " AND Actual_Prognosis_MD <> 0"
sSQL = sSQL & " ORDER by sidetrack,welltype,Well_Formation_Tops_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
'      Set vbTable = Nothing
'      Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
      lRow = 1
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      'vbTable.cell(lRow, 1).Width = sngSectionWidth
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      
      sCurrHoleID = ""
      
      lRow = 0
      lRowData = 0
      
      Set oLayer = oRptObject.CLayers(1)
      
      'lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
      
         'Size the columns
         vbTable.Rows(2).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         vbTable.Rows(2).Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         vbTable.Rows(2).Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         vbTable.Rows(2).Cells(4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         vbTable.Rows(2).Cells(5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
         vbTable.Rows(2).Cells(6).Width = sngSectionWidth - vbTable.Rows(2).Cells(1).Width - vbTable.Rows(2).Cells(2).Width - vbTable.Rows(2).Cells(3).Width - vbTable.Rows(2).Cells(4).Width - vbTable.Rows(2).Cells(4).Width
      End If
      Do While Not rs.EOF
         If rs.Fields("HoleID").Value <> sCurrHoleID Then
            
            If lRowData <> 0 Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbTable.Rows(lRowData).Range.Start
               vbRange.End = vbTable.Range.End
               Border vbRange
            End If
            
            If Not (vbTable Is Nothing) Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
            End If
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
            lRow = lRow + 1
            vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth
            
            If Not IsNull(rs.Fields("WellType").Value) Then
               If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
                  Set vbRange = vbTable.Range
                  vbRange.Start = vbRange.End
                  Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
                  lRow = lRow + 1
                  vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth
                  
                  Border vbRange
                  DataHeaderText rs.Fields("WellType").Value, vbTable.Cell(lRow, 1).Range
               End If
            End If
            
            sCurrHoleID = rs.Fields("HoleID").Value
         
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 6)
            lRow = lRow + 1
            
            Set oLayer = oRptObject.CLayers(1)
            
            vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
            vbTable.Cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
            vbTable.Cell(lRow, 6).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width - vbTable.Cell(lRow, 5).Width
            
            vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
            vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
            vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
            vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
            vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
            vbTable.Cell(lRow + 1, 6).Width = vbTable.Cell(lRow, 6).Width
            
            'Border the headers
            vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            DataHeaderText "Formation Name", vbTable.Cell(lRow, 1).Range
            DataHeaderText "MDRT", vbTable.Cell(lRow, 2).Range
            DataHeaderText "TVDRT", vbTable.Cell(lRow, 3).Range
            DataHeaderText "TVD" & g_ElevationCode, vbTable.Cell(lRow, 4).Range
            DataHeaderText "Thickness", vbTable.Cell(lRow, 5).Range
            DataHeaderText "Comments", vbTable.Cell(lRow, 6).Range
            
            DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_MD") & ")", vbTable.Cell(lRow + 1, 2).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 1, 3).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 1, 4).Range
            If bUseThicknessTVT Then
               DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessTVT") & ")", vbTable.Cell(lRow + 1, 5).Range
            Else
               DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessMD") & ")", vbTable.Cell(lRow + 1, 5).Range
            End If
            DataHeaderText "", vbTable.Cell(lRow + 1, 6).Range
            lRow = lRow + 1
         
            lRowData = lRow + 1
         End If
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         lRow = lRow + 1
         
         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRowData - 1, 1).Width
         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRowData - 1, 2).Width
         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRowData - 1, 3).Width
         vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRowData - 1, 4).Width
         vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRowData - 1, 5).Width
         vbTable.Cell(lRow, 6).Width = vbTable.Cell(lRowData - 1, 6).Width
         
         If Not IsNull(rs.Fields("Formation_Name").Value) Then
            DataValueText rs.Fields("Formation_Name").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_MD").Value) Then
            DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.Fields("Actual_Prognosis_MD").Value), "0.0"), vbTable.Cell(lRow, 2).Range
            vbTable.Cell(lRow, 2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then
            DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value), "0.0"), vbTable.Cell(lRow, 3).Range
            vbTable.Cell(lRow, 3).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then '-sRigRTAboveDatum
            DataValueText "-" & Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value) - sRigRTAboveDatum, "0.0"), vbTable.Cell(lRow, 4).Range
            vbTable.Cell(lRow, 4).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            DataValueText "", vbTable.Cell(lRow, 4).Range
         End If
         If bUseThicknessTVT Then
            If Not IsNull(rs.Fields("ThicknessTVT").Value) Then
               DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessTVT", rs.Fields("ThicknessTVT").Value), "0.0"), vbTable.Cell(lRow, 5).Range
               vbTable.Cell(lRow, 5).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
            Else
               DataValueText "-", vbTable.Cell(lRow, 5).Range
            End If
         Else
            If Not IsNull(rs.Fields("ThicknessMD").Value) Then
               DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessMD", rs.Fields("ThicknessMD").Value), "0.0"), vbTable.Cell(lRow, 5).Range
               vbTable.Cell(lRow, 5).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
            Else
               DataValueText "-", vbTable.Cell(lRow, 5).Range
            End If
         End If
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 6).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         rs.MoveNext
         'lRow = lRow + 1
      Loop
      
      If lRowData <> 0 Then
         Set vbRange = vbTable.Range
         vbRange.Start = vbTable.Rows(lRowData).Range.Start
         vbRange.End = vbTable.Range.End
         Border vbRange
      End If
      
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth
      DataValueText "", vbTable.Cell(lRow, 1).Range
   
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
      lRow = lRow + 1
      
      Set oLayer = oRptObject.CLayers(2)
      
      'vbTable.Rows(lRow + 1).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      'vbTable.Rows(lRow + 1).Cells(2).Width = sngSectionWidth - vbTable.Rows(lRow + 1).Cells(1).Width
      'vbTable.Rows(lRow).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      'vbTable.Rows(lRow).Cells(2).Width = sngSectionWidth - vbTable.Rows(lRow).Cells(1).Width
      vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      vbTable.Cell(lRow + 1, 2).Width = sngSectionWidth - vbTable.Cell(lRow + 1, 1).Width
      
      Border vbTable.Rows(lRow).Range
      
      DataHeaderText "Prepared by:", vbTable.Cell(lRow + 1, 1).Range
      
      'Set vbRange = vbSection.Range
      'vbRange.Start = vbRange.End
      'vbSection.Range.Start = vbSection.Range.End
      '
      'DataHeaderText "Prepared by:", vbTable.Cell(lRow + 1, 1).Range
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("UserSetName").Value, vbTable.Cell(lRow + 1, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRow + 1, 2).Range
         End If
      Else
         DataValueText "", vbTable.Cell(lRow + 1, 2).Range
      End If

      'Border the data
'      vbRange.Start = vbTable.Rows(4).Cells(1).Range.Start
'      vbRange.End = vbTable.Range.End
'      Border vbRange
      
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub WirelineLogging_TemperatureSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub WirelineLogging_TemperatureSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rsHeader As ADODB.Recordset
Dim rsDetail As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sTxt As String
Dim sCurrWHAuto As String
Dim lRowData As Long
Dim sngTemp As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sCurrWellType As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Wireline_Logging_Temperature_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
      
      
      
      '& " WHERE tblSidetrack.HoleId = " & SqlGUID(g_HoleID)
      sSQL = "SELECT WellType,WHAuto, Suite, Bit_Size" _
         & " FROM  Wireline_Header_Table, tblSidetrack " _
         & " WHERE tblSidetrack.WellID = " & SqlGUID(g_WellID) _
         & " AND   Wireline_Header_Table.HoleId = tblSidetrack.HoleId " _
         & " ORDER BY ko_depth,Suite" 'Dates, Suite"
      
      RWEB_Open
      Set rsHeader = New ADODB.Recordset
      rsHeader.CursorLocation = adUseClient
      rsHeader.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsHeader.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
   If rsHeader.BOF Or rsHeader.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      'Set vbTable = Nothing
      'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      'lRow = 1
      'vbTable.Cell(lRow, 1).Width = sngSectionWidth
      '
      'SectionHeaderText oRptObject.HeadingCaption, vbTable.Cell(lRow, 1).Range, iLevel 'CHDR_WIRELINE_LOGGING_TEMPERATURE_SUMMARY
      'Border vbTable.Cell(lRow, 1).Range
      
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'      vbTable.Cell(lRow, 1).Width = sngSectionWidth
'      lRow = 1
'      DataHeaderText rsHeader.Fields("WellType").Value & " Section", vbTable.Cell(lRow, 1).Range
'      Border vbTable.Cell(lRow, 1).Range
'      InsertEndOfSection vbSection, vbCrLf
'      Set vbTable = Nothing
      
      lRow = 0
      sCurrWHAuto = ""
      sCurrWellType = ""
      
      Do While Not rsHeader.EOF
      
         If rsHeader.Fields("WellType").Value <> sCurrWellType Then
            If UCase(rsHeader.Fields("WellType").Value) <> "MAIN" Then
               InsertEndOfSection vbSection, vbCrLf
               Set vbRange = vbSection.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               lRow = 1
               DataHeaderText rsHeader.Fields("WellType").Value & " Section", vbTable.Cell(lRow, 1).Range
               Border vbTable.Cell(lRow, 1).Range
               InsertEndOfSection vbSection, vbCrLf
               Set vbTable = Nothing
               lRow = 0
            End If
            
            sCurrWellType = rsHeader.Fields("WellType").Value
         End If
         
         If rsHeader.Fields("WHAuto").Value <> sCurrWHAuto Then
            
            If sCurrWHAuto <> "" Then
               'Border previous data
               'vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
               
               'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
               'vbRange.End = vbTable.Range.End
               'Border vbRange
            
               If (Not vbTable Is Nothing) Then
                  Set vbRange = vbTable.Range
                  vbRange.Start = vbRange.End
                  Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
                  
                  lRow = lRow + 1
                  vbTable.Cell(lRow, 1).Width = sngSectionWidth
               End If
            End If
            
            sCurrWHAuto = rsHeader.Fields("WHAuto").Value
         End If
         
         'Logging Suite
         If (Not vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         Else
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
         End If
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
         lRow = lRow + 1
         
         Set oLayer = oRptObject.CLayers(1)
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         vbTable.Cell(lRow, 4).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width
         
         
         DataHeaderText "Logging Suite #:", vbTable.Cell(lRow, 1).Range
         DataHeaderText "Hole Size:", vbTable.Cell(lRow, 3).Range
         
         If Not IsNull(rsHeader.Fields("Suite").Value) Then
            DataValueText rsHeader.Fields("Suite").Value, vbTable.Cell(lRow, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rsHeader.Fields("Bit_Size").Value) Then
            sTxt = Format(cu.getX("Wireline_Header_Table", "Bit_Size", rsHeader.Fields("Bit_Size").Value), "0.000")
            sTxt = sTxt & " " & cu.Label("Wireline_Header_Table", "Bit_Size")
            DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 4).Range
         End If
         
         'Mud
         sSQL = "SELECT Date_Mud_Check,Date_Time_Circ_Stopped,Circ_Time"
         sSQL = sSQL & " FROM Wireline_Mud_Table"
         sSQL = sSQL & " WHERE WHAuto=" & SqlGUID(rsHeader.Fields("WHAuto").Value)
         RWEB_Open
         Set rsDetail = New ADODB.Recordset
         rsDetail.CursorLocation = adUseClient
         rsDetail.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rsDetail.ActiveConnection = Nothing
         RWEB_Close
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         lRow = lRow + 1
         
         Set oLayer = oRptObject.CLayers(2)
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         vbTable.Cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
         vbTable.Cell(lRow, 6).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width - vbTable.Cell(lRow, 5).Width
         
         DataHeaderText "Date Mud Check:", vbTable.Cell(lRow, 1).Range
         DataHeaderText "Date/Time Circ. Stopped:", vbTable.Cell(lRow, 3).Range
         DataHeaderText "Circ. Time:", vbTable.Cell(lRow, 5).Range
         
         If Not rsDetail.EOF Then
            If Not IsNull(rsDetail.Fields("Date_Mud_Check").Value) Then
               DataValueText Format(rsDetail.Fields("Date_Mud_Check").Value, "dd-Mmm-yyyy"), vbTable.Cell(lRow, 2).Range
            End If
            If Not IsNull(rsDetail.Fields("Date_Time_Circ_Stopped").Value) Then
               DataValueText Format(rsDetail.Fields("Date_Time_Circ_Stopped").Value, "dd-Mmm-yyyy hh:mm"), vbTable.Cell(lRow, 4).Range
            End If
            If Not IsNull(rsDetail.Fields("Circ_Time").Value) Then
               sTxt = Format(cu.getX("Wireline_Mud_Table", "Circ_Time", rsDetail.Fields("Circ_Time").Value), "0.00") & " (" & cu.Label("Wireline_Mud_Table", "Circ_Time") & ")"
               DataValueText sTxt, vbTable.Cell(lRow, 6).Range
            End If
         Else
            DataValueText "", vbTable.Cell(lRow, 2).Range
            DataValueText "", vbTable.Cell(lRow, 4).Range
            DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         'Border the headings
         vbRange.Start = vbTable.Cell((lRow - 1), 1).Range.Start
         vbRange.End = vbTable.Range.End
         Border vbRange
         
         'Logging Runs
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 5)
         lRow = lRow + 1
         
         Set oLayer = oRptObject.CLayers(3)
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         vbTable.Cell(lRow, 5).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width
         
         vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
         vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
         vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
         vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
         vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
         
         'Border the headings
         vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
         vbRange.End = vbTable.Range.End
         Border vbRange
         
         DataHeaderText "Run", vbTable.Cell(lRow, 1).Range
         DataHeaderText "Tool String", vbTable.Cell(lRow, 2).Range
         DataHeaderText "Logged Interval", vbTable.Cell(lRow, 3).Range
         DataHeaderText "BHT " & cu.Label("Wireline_Run_Table", "Max_BHT") & " / Time", vbTable.Cell(lRow, 4).Range
         DataHeaderText "Comments", vbTable.Cell(lRow, 5).Range
         
         lRow = lRow + 1
         DataHeaderText "#", vbTable.Cell(lRow, 1).Range
         DataHeaderText "", vbTable.Cell(lRow, 2).Range
         DataHeaderText "(" & cu.Label("Wireline_Run_Table", "Log_From_Depth") & ")", vbTable.Cell(lRow, 3).Range
         DataHeaderText "Since Last Circ.", vbTable.Cell(lRow, 4).Range
         DataHeaderText "", vbTable.Cell(lRow, 5).Range
         
         sSQL = "SELECT Run_Number,Run_Date, Date_Time_On_Bottom, Max_BHT, MaxBHTDepth, Tool_String, " _
            & " Log_From_Depth, Log_To_Depth, Wireline_Run_Table.Comments, " _
            & " Date_Time_Circ_Stopped " _
            & " FROM Wireline_Run_Table, Wireline_Mud_Table " _
            & " WHERE Wireline_Run_Table.WHAuto = " & SqlGUID(rsHeader.Fields("WHAuto").Value) _
            & " AND  Wireline_Mud_Table.WMAuto = Wireline_Run_Table.WMAuto"
         sSQL = sSQL & " ORDER BY Seq,Run_Number"
         RWEB_Open
         Set rsDetail = New ADODB.Recordset
         rsDetail.CursorLocation = adUseClient
         rsDetail.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rsDetail.ActiveConnection = Nothing
         RWEB_Close
         
         'lRow = 6
         If Not (rsDetail.BOF And rsDetail.EOF) Then
            rsDetail.MoveFirst
         Else
            'Create empty row
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
            lRow = lRow + 1
            lRowData = lRow
         
            'Size the columns
            vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
            vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
            vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
            vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
            vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
         End If
         
         Do While Not rsDetail.EOF
            
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
            
            lRow = lRow + 1
            
            'Size the columns
            vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
            vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
            vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
            vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
            vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
            
            If rsDetail.AbsolutePosition = 1 Then
               lRowData = lRow
            End If
            
            If Not IsNull(rsDetail.Fields("Run_Number").Value) Then
               DataValueText rsDetail.Fields("Run_Number").Value, vbTable.Cell(lRow, 1).Range
            End If
            If Not IsNull(rsDetail.Fields("Tool_String").Value) Then
               DataValueText rsDetail.Fields("Tool_String").Value, vbTable.Cell(lRow, 2).Range
            End If
            If Not IsNull(rsDetail.Fields("Log_From_Depth").Value) Then
               sTxt = Format(cu.getX("Wireline_Run_Table", "Log_From_Depth", rsDetail.Fields("Log_From_Depth").Value), "0.0")
               sTxt = sTxt & " - "
               sTxt = Format(cu.getX("Wireline_Run_Table", "Log_To_Depth", rsDetail.Fields("Log_To_Depth").Value), "0.0")
               DataValueText sTxt, vbTable.Cell(lRow, 3).Range
            End If
            
            sTxt = ""
            If Not IsNull(rsDetail.Fields("Log_From_Depth").Value) Then
               sTxt = Format(cu.getX("Wireline_Run_Table", "Log_From_Depth", rsDetail.Fields("Log_From_Depth").Value), "0.0")
            End If
            sTxt = sTxt & " - "
            If Not IsNull(rsDetail.Fields("Log_To_Depth").Value) Then
               sTxt = sTxt & Format(cu.getX("Wireline_Run_Table", "Log_To_Depth", rsDetail.Fields("Log_To_Depth").Value), "0.0")
            End If
            DataValueText sTxt, vbTable.Cell(lRow, 3).Range
            
            sTxt = ""
            If Not IsNull(rsDetail.Fields("Max_BHT").Value) Then
               sTxt = Format(cu.getX("Wireline_Run_Table", "Max_BHT", rsDetail.Fields("Max_BHT").Value), "0.000")
            End If
            sTxt = sTxt & " / "
            If (Not IsNull(rsDetail.Fields("Date_Time_Circ_Stopped").Value)) And (Not IsNull(rsDetail.Fields("Date_Time_On_Bottom").Value)) Then
               sngTemp = DateDiff("n", rsDetail.Fields("Date_Time_Circ_Stopped").Value, rsDetail.Fields("Date_Time_On_Bottom").Value)
               sngTemp = sngTemp / 60
               sTxt = sTxt & Format(sngTemp, "0.00")
            End If
            DataValueText sTxt, vbTable.Cell(lRow, 4).Range
            
            If Not IsNull(rsDetail.Fields("Comments").Value) Then
               DataValueText rsDetail.Fields("Comments").Value, vbTable.Cell(lRow, 5).Range
            Else
               DataValueText "", vbTable.Cell(lRow, 5).Range
            End If
            rsDetail.MoveNext
            'lRow = lRow + 1
         Loop
         
         'Border the data
         vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
         vbRange.End = vbTable.Range.End
         Border vbRange
      
         rsHeader.MoveNext
      Loop

exit_sub:
   Exit Sub
   
err_handler:
   Resume Next
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub WirelinePressureSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub WirelinePressureSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String
Dim nPressureTypes As Long
Dim sCurWRAuto As String
Dim iPressureType As Long
Dim sngTotal As Long
Dim sPressureResult() As String
Dim sPressureSummary() As String
Dim lvar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = 1
      SectionHeaderText CHDR_WIRELINE_PRESSURE_SUMMARY, vbTable.Cell(lRow, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
'StillToDo
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      
      sSQL = "SELECT DISTINCT Pretest_Result"
      sSQL = sSQL & " FROM Wireline_Pressure_Data_Table, Wireline_Run_Table, "
      sSQL = sSQL & " Wireline_Header_Table " 'Wireline_Pressure_Header_Table,
      sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      'sSQL = sSQL & " AND wireline_pressure_header_table.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " AND wireline_pressure_data_table.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " AND Wireline_Header_Table.HoleID=" & SqlGUID(g_HoleID)
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            lvar = lvar + 1
            ReDim Preserve sPressureResult(lvar)
            sPressureResult(lvar) = rs.Fields("Pretest_Result").Value
            
            rs.MoveNext
         Loop
      End If
      
      If UBound(sPressureResult) = 0 Then
         GoTo exit_sub
      End If
      
      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,Pretest_Result,COUNT(Pretest_Result) CountResult"
      sSQL = sSQL & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table, Wireline_Header_Table"
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,"
      sSQL = sSQL & "          Wireline_Pressure_Data_Table.WRAuto,Pretest_Result"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lvar = lvar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lvar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lvar) = rs.Fields("Suite").Value
               sPressureSummary(3, lvar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("Pretest_Result").Value Then
                  sPressureSummary(3 + iPressureType, lvar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lvar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lvar = 1 To UBound(sPressureResult) + 1
         If lvar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lvar), vbTable.Cell(lRow, lvar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lvar + 1).Range
            
         End If
      Next lvar
      'border
      
      Set vbRange = vbTable.Cell(lRow, 2).Range
      vbRange.Start = vbTable.Cell(lRow, 2).Range.Start
      vbRange.End = vbTable.Rows(lRow).Cells(vbTable.Rows(lRow).Cells.Count).Range.End
      Border vbRange
      
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, UBound(sPressureSummary, 2), UBound(sPressureSummary))
      
      lRow = lRow + 1
      For iPressureType = 1 To UBound(sPressureSummary, 2)
         For lvar = 1 To UBound(sPressureSummary)
            If lvar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lvar, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
               'lVar = lVar + 1
            ElseIf lvar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = "Run " & sPressureSummary(lvar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
            ElseIf lvar = 3 Then
               'lVar = lVar + 1
            Else
               If lvar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               Else
                  DataHeaderText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               End If
            End If
               
            Border vbTable.Cell(lRow + iPressureType, lvar).Range
         
         Next lvar
      Next
      
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      For lvar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lvar).Width = vbTable.Cell(4, lvar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lvar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lvar).Width = vbTable.Cell(lRow - 1, lvar + 1).Width
         Border vbTable.Cell(lRow, lvar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lvar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lvar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lvar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn

exit_sub:
   Exit Sub
End Sub


#If EarlyBind Then
   Public Sub SidewallCoreShotSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub SidewallCoreShotSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
'Dim sTxt As String
Dim sCurrWRAuto As String
Dim lRowData As Long
'Dim sngTemp As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Sidewall_Core_Shot_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      'Set vbTable = Nothing
      'Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
      'lRow = 1
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      'vbTable.cell(lRow, 1).Width = sngSectionWidth
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      'Border vbTable.cell(lRow, 1).range
      
      sSQL = "SELECT SWC_Shot_Table.WRAuto, SWC_Shot_Table.SWC_Number, SWC_Shot_Table.SWC_Depth, SWC_Shot_Table.Shot_Type, "
      sSQL = sSQL & " SWC_Shot_Table.Result, SWC_Shot_Table.Comments, SWC_Shot_Table.Summary, Wireline_Run_Table.Run_Number, "
      sSQL = sSQL & " Wireline_Run_Table.Run_Date, Wireline_Run_Table.Tool_String, Wireline_Header_Table.Suite, "
      sSQL = sSQL & " tblSideTrack.WellID , tblSideTrack.WellType "
      sSQL = sSQL & " FROM ((SWC_Shot_Table INNER JOIN Wireline_Run_Table ON "
      sSQL = sSQL & "       SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto) "
      sSQL = sSQL & "   INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto) "
      sSQL = sSQL & "   INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleId = tblSideTrack.HoleId "
      sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(g_WellID)
      sSQL = sSQL & " ORDER BY Suite,Run_Number,SWC_Number "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
   
      
      lRow = 0
      sCurrWRAuto = ""
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
         lRow = lRow + 1
         vbTable.Cell(lRow, 1).Width = sngSectionWidth

      End If
      
      Do While Not rs.EOF
         If rs.Fields("WRAuto").Value <> sCurrWRAuto Then
            
            If sCurrWRAuto <> "" Then
               'Border previous data
               'vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
               vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
               vbRange.End = vbTable.Range.End
               Border vbRange
            
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               
               'lRow = lRow + 1
               'vbTable.Cell(lRow, 1).Width = sngSectionWidth
               vbTable.Cell(vbTable.Rows.Count, 1).Width = sngSectionWidth
               
            End If
            
            sCurrWRAuto = rs.Fields("WRAuto").Value
            
            'Header Section
            
            'Logging Suite
            If Not (vbTable Is Nothing) Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
            End If
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
            
            lRow = lRow + 1
            

            'Size the columns
            Set oLayer = oRptObject.CLayers(1)
            vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow, 4).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width
            
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
            Set oLayer = oRptObject.CLayers(2)
            vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow + 1, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow + 1, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow + 1, 4).Width = sngSectionWidth - vbTable.Cell(lRow + 1, 1).Width - vbTable.Cell(lRow + 1, 2).Width - vbTable.Cell(lRow + 1, 3).Width

            DataHeaderText "Suite #:", vbTable.Cell(lRow, 1).Range
            DataHeaderText "Date:", vbTable.Cell(lRow, 3).Range
            DataHeaderText "Run #:", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "Tool String:", vbTable.Cell(lRow + 1, 3).Range
            
            If Not rs.EOF Then
               If Not IsNull(rs.Fields("Suite").Value) Then
                  DataValueText rs.Fields("Suite").Value, vbTable.Cell(lRow, 2).Range
               Else
                  DataValueText "", vbTable.Cell(lRow, 2).Range
               End If
               If Not IsNull(rs.Fields("Run_Date").Value) Then
                  DataValueText Format(rs.Fields("Run_Date").Value, "dd-Mmm-yyyy"), vbTable.Cell(lRow, 4).Range
               Else
                  DataValueText "", vbTable.Cell(lRow, 4).Range
               End If
               If Not IsNull(rs.Fields("Run_Number").Value) Then
                  DataValueText rs.Fields("Run_Number").Value, vbTable.Cell(lRow + 1, 2).Range
               Else
                  DataValueText "", vbTable.Cell(lRow + 1, 2).Range
               End If
               If Not IsNull(rs.Fields("Tool_String").Value) Then
                  DataValueText rs.Fields("Tool_String").Value, vbTable.Cell(lRow + 1, 4).Range
               Else
                  DataValueText "", vbTable.Cell(lRow + 1, 4).Range
               End If
            Else
               DataValueText "", vbTable.Cell(lRow, 2).Range
               DataValueText "", vbTable.Cell(lRow, 4).Range
               DataValueText "", vbTable.Cell(lRow + 1, 2).Range
               DataValueText "", vbTable.Cell(lRow + 1, 4).Range
            End If
            
            'Border the headings
            vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            'Logging Runs
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 6)
            lRow = lRow + 2
            
            'Size the columns
            Set oLayer = oRptObject.CLayers(3)
            vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
            vbTable.Cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
            vbTable.Cell(lRow, 6).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width - vbTable.Cell(lRow, 5).Width
            
            vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
            vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
            vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
            vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
            vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
            vbTable.Cell(lRow + 1, 6).Width = vbTable.Cell(lRow, 6).Width
            
            'Border the headings
            vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            DataHeaderText "SWC #", vbTable.Cell(lRow, 1).Range
            DataHeaderText "Depth", vbTable.Cell(lRow, 2).Range
            DataHeaderText "Shot Type", vbTable.Cell(lRow, 3).Range
            DataHeaderText "Result", vbTable.Cell(lRow, 4).Range
            DataHeaderText "Lithology", vbTable.Cell(lRow, 5).Range
            DataHeaderText "Comments", vbTable.Cell(lRow, 6).Range
            
            DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "(" & cu.Label("SWC_Shot_Table", "SWC_Depth") & ")", vbTable.Cell(lRow + 1, 2).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 3).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 4).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 5).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 6).Range
            
            lRow = lRow + 2
            lRowData = lRow
         End If
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         
         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
         vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
         vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
         vbTable.Cell(lRow, 6).Width = vbTable.Cell(lRow - 1, 6).Width
         
         If Not IsNull(rs.Fields("SWC_Number").Value) Then
            DataValueText rs.Fields("SWC_Number").Value, vbTable.Cell(lRow, 1).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 1).Range
         End If
         
         If Not IsNull(rs.Fields("SWC_Depth").Value) Then
            DataValueText Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0"), vbTable.Cell(lRow, 2).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 2).Range
         End If
         
         If Not IsNull(rs.Fields("Shot_Type").Value) Then
            DataValueText rs.Fields("Shot_Type").Value, vbTable.Cell(lRow, 3).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 3).Range
         End If
         
         If Not IsNull(rs.Fields("Result").Value) Then
            DataValueText rs.Fields("Result").Value, vbTable.Cell(lRow, 4).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 4).Range
         End If
         
         If Not IsNull(rs.Fields("Summary").Value) Then
            DataValueText rs.Fields("Summary").Value, vbTable.Cell(lRow, 5).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 5).Range
         End If
         
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 6).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      If lRowData = 0 Then lRowData = vbTable.Rows.Count
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub SidewallCoreRecoveryTabularSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub SidewallCoreRecoveryTabularSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String
Dim nPressureTypes As Long
Dim sCurWRAuto As String
Dim iPressureType As Long
Dim sngTotal As Long
Dim sPressureResult() As String
Dim sPressureSummary() As String
Dim lvar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_SIDEWALL_CORE_RECOVERY_TABULAR_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
'StillToDo
      lRow = 1
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      
      lRow = lRow + 1
      
      'sSQL = "SELECT DISTINCT Pretest_Result"
      'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table, Wireline_Run_Table, "
      'sSQL = sSQL & " Wireline_Header_Table " 'Wireline_Pressure_Header_Table,
      'sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      ''sSQL = sSQL & " AND wireline_pressure_header_table.WRAuto=Wireline_Run_Table.WRAuto"
      'sSQL = sSQL & " AND wireline_pressure_data_table.WRAuto=Wireline_Run_Table.WRAuto"
      'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      
      sSQL = " SELECT DISTINCT Result"
      sSQL = sSQL & " FROM SWC_Shot_Table, Wireline_Run_Table, Wireline_Header_Table, tblSideTrack"
      sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " AND SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND Wireline_Header_Table.HoleId = tblSideTrack.HoleId"
      sSQL = sSQL & " AND Result IS NOT NULL"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            lvar = lvar + 1
            ReDim Preserve sPressureResult(lvar)
            sPressureResult(lvar) = rs.Fields("Result").Value
            
            rs.MoveNext
         Loop
      End If
      
      If UBound(sPressureResult) = 0 Then
         GoTo exit_sub
      End If
      
'      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,Pretest_Result,COUNT(Pretest_Result) CountResult"
'      sSQL = sSQL & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table, Wireline_Header_Table"
'      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
'      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
'      sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
'      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,"
'      sSQL = sSQL & "          Wireline_Pressure_Data_Table.WRAuto,Pretest_Result"
'      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
'      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,rec_quality,COUNT(rec_quality) CountResult"
'      sSQL = sSQL & " FROM tblMcores, Wireline_Run_Table, Wireline_Header_Table"
'      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
'      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
'      sSQL = sSQL & " AND tblMcores.WRAuto=Wireline_Run_Table.WRAuto"
'      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,tblMcores.WRAuto,rec_quality"
'      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      sSQL = " SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,Result,COUNT(Result) CountResult "
      sSQL = sSQL & " FROM SWC_Shot_Table, Wireline_Run_Table, Wireline_Header_Table "
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
      sSQL = sSQL & " AND SWC_Shot_Table.WRAuto=Wireline_Run_Table.WRAuto "
      sSQL = sSQL & " AND Result IS NOT NULL "
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,SWC_Shot_Table.WRAuto,Result "
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lvar = lvar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lvar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lvar) = rs.Fields("Suite").Value
               sPressureSummary(3, lvar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("Result").Value Then
                  sPressureSummary(3 + iPressureType, lvar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lvar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lvar = 1 To UBound(sPressureResult) + 1
         If lvar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lvar), vbTable.Cell(lRow, lvar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lvar + 1).Range
            
         End If
      Next lvar
      
      'Border headings
      Set vbRange = vbTable.Cell(lRow, 2).Range
      vbRange.Start = vbTable.Cell(lRow, 2).Range.Start
      vbRange.End = vbTable.Rows(lRow).Cells(vbTable.Rows(lRow).Cells.Count).Range.End
      Border vbRange
      
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, UBound(sPressureSummary, 2), UBound(sPressureSummary))
      
      lRow = lRow + 1
      For iPressureType = 1 To UBound(sPressureSummary, 2)
         For lvar = 1 To UBound(sPressureSummary)
            If lvar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lvar + 1, iPressureType) '& " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
               
               'lVar = lVar + 1
            ElseIf lvar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = " Run " & sPressureSummary(lvar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
               'lVar = lVar + 1
            ElseIf lvar = 3 Then
               'vbTable.Cell(lRow, lVar).Width = 0
            Else
               If lvar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               Else
                  DataHeaderText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               End If
            End If
            
            Border vbTable.Cell(lRow + iPressureType, lvar).Range
         
         Next lvar
      Next
      
      'vbTable.Cell(4, 3).Width = 0
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      
      For lvar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lvar).Width = vbTable.Cell(4, lvar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lvar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lvar).Width = vbTable.Cell(lRow - 1, lvar + 1).Width
         Border vbTable.Cell(lRow, lvar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lvar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lvar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lvar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn
      
exit_sub:
   Exit Sub
End Sub


#If EarlyBind Then
   Public Sub RotaryCoringSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub RotaryCoringSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
'Dim sTxt As String
Dim sCurrWRAuto As String
Dim lRowData As Long
'Dim sngTemp As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Rotary_Coring_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      
      Set vbTable = Nothing
'      Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
'      lRow = 1
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
'      vbTable.cell(lRow, 1).Width = sngSectionWidth
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
'      Border vbTable.cell(lRow, 1).range
      
      sSQL = "SELECT tblMcores.WRAuto,tblMcores.coreno,tblMcores.core_depth,tblMcores.summary,tblMcores.rec_length, "
      sSQL = sSQL & " tblMcores.rec_quality,tblMcores.comments,Wireline_Run_Table.Run_Number, "
      sSQL = sSQL & " Wireline_Run_Table.Run_Date,Wireline_Run_Table.Tool_String,Wireline_Header_Table.Suite, "
      sSQL = sSQL & " tblSideTrack.WellID,tblSideTrack.WellType"
      sSQL = sSQL & " FROM "
      sSQL = sSQL & " (((tblMcores tblMcores INNER JOIN Wireline_Run_Table ON"
      sSQL = sSQL & " tblMcores.WRAuto = Wireline_Run_Table.WRAuto)"
      sSQL = sSQL & " INNER JOIN Wireline_Header_Table Wireline_Header_Table ON"
      sSQL = sSQL & "   Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto)"
      sSQL = sSQL & " INNER JOIN tblSideTrack tblSideTrack ON"
      sSQL = sSQL & "   Wireline_Header_Table.HoleID = tblSideTrack.HoleID)"
      sSQL = sSQL & " INNER JOIN Well_Table Well_Table ON"
      sSQL = sSQL & "   tblSideTrack.WellID = Well_Table.Seq"
      sSQL = sSQL & " WHERE tblSidetrack.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " ORDER BY Suite,Run_Number,coreno"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      sCurrWRAuto = ""
      
      
      'lRow = 6
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
         lRow = lRow + 1
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
      End If
      
      Do While Not rs.EOF
         If rs.Fields("WRAuto").Value <> sCurrWRAuto Then
            
            If sCurrWRAuto <> "" Then
               'Border previous data
               'vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
               vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
               vbRange.End = vbTable.Range.End
               Border vbRange
            
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               
               'lRow = lRow + 1
               'vbTable.Cell(lRow, 1).Width = sngSectionWidth
               vbTable.Cell(vbTable.Rows.Count, 1).Width = sngSectionWidth
            End If
         
            sCurrWRAuto = rs.Fields("WRAuto").Value
         
            If Not (vbTable Is Nothing) Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
            End If
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 4)
            lRow = lRow + 1
            
            'Size the columns
            Set oLayer = oRptObject.CLayers(1)
            vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow, 4).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width
            
            Set oLayer = oRptObject.CLayers(2)
            vbTable.Cell(lRow + 1, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow + 1, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow + 1, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow + 1, 4).Width = sngSectionWidth - vbTable.Cell(lRow + 1, 1).Width - vbTable.Cell(lRow + 1, 2).Width - vbTable.Cell(lRow + 1, 3).Width

            'Border the headers
            vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            DataHeaderText "Suite #: ", vbTable.Cell(lRow, 1).Range
            DataHeaderText "Date:", vbTable.Cell(lRow, 3).Range
            DataHeaderText "Run #:", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "Tool String:", vbTable.Cell(lRow + 1, 3).Range
            
            If Not rs.EOF Then
               DataValueText rs.Fields("Suite").Value, vbTable.Cell(lRow, 2).Range
               DataValueText Format(rs.Fields("Run_Date").Value, "dd-Mmm-yyyy"), vbTable.Cell(lRow, 4).Range
               DataValueText rs.Fields("Run_Number").Value, vbTable.Cell(lRow + 1, 2).Range
               DataValueText rs.Fields("Tool_String").Value, vbTable.Cell(lRow + 1, 4).Range
            Else
               DataValueText "", vbTable.Cell(lRow, 2).Range
               DataValueText "", vbTable.Cell(lRow, 4).Range
               DataValueText "", vbTable.Cell(lRow + 1, 2).Range
               DataValueText "", vbTable.Cell(lRow + 1, 4).Range
            End If
            
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 5)
            lRow = lRow + 2
            
            'Size the columns
            Set oLayer = oRptObject.CLayers(3)
            vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
            vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
            vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
            vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
            vbTable.Cell(lRow, 5).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width
            
            vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
            vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
            vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
            vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
            vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
            
            
            'Border the headers
            vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            DataHeaderText "Core #", vbTable.Cell(lRow, 1).Range
            DataHeaderText "Depth", vbTable.Cell(lRow, 2).Range
            DataHeaderText "Lithology", vbTable.Cell(lRow, 3).Range
            DataHeaderText "Recovery Length", vbTable.Cell(lRow, 4).Range
            DataHeaderText "Comments", vbTable.Cell(lRow, 5).Range
            
            DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "(" & cu.Label("tblMcores", "Core_Depth") & ")", vbTable.Cell(lRow + 1, 2).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 3).Range
            DataHeaderText "(" & cu.Label("tblMcores", "rec_length") & ")", vbTable.Cell(lRow + 1, 4).Range
            DataHeaderText "", vbTable.Cell(lRow + 1, 5).Range
      
            lRow = lRow + 2
            lRowData = lRow
         End If
      
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
         
         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
         vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
         vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
         
         If Not IsNull(rs.Fields("CoreNo").Value) Then
            DataValueText rs.Fields("CoreNo").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Core_Depth").Value) Then
            DataValueText Format(cu.getX("tblMcores", "Core_Depth", rs.Fields("Core_Depth").Value), "0.0"), vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Summary").Value) Then
            DataValueText rs.Fields("Summary").Value, vbTable.Cell(lRow, 3).Range
         End If
         If Not IsNull(rs.Fields("rec_length").Value) Then
            DataValueText Format(cu.getX("tblMcores", "rec_length", rs.Fields("rec_length").Value), "0.00"), vbTable.Cell(lRow, 4).Range
         End If
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 5).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 5).Range
         End If
         
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      If lRowData = 0 Then lRowData = vbTable.Rows.Count
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub RotaryCoreRecoveryTabularSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub RotaryCoreRecoveryTabularSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String
Dim nPressureTypes As Long
Dim sCurWRAuto As String
Dim iPressureType As Long
Dim sngTotal As Long
Dim sPressureResult() As String
Dim sPressureSummary() As String
Dim lvar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_ROTARY_CORE_RECOVERY_TABULAR_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
'StillToDo
      lRow = 1
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      
      lRow = lRow + 1
      
      'sSQL = "SELECT DISTINCT Pretest_Result"
      'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table, Wireline_Run_Table, "
      'sSQL = sSQL & " Wireline_Header_Table " 'Wireline_Pressure_Header_Table,
      'sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      ''sSQL = sSQL & " AND wireline_pressure_header_table.WRAuto=Wireline_Run_Table.WRAuto"
      'sSQL = sSQL & " AND wireline_pressure_data_table.WRAuto=Wireline_Run_Table.WRAuto"
      'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      
      sSQL = "SELECT DISTINCT rec_quality"
      sSQL = sSQL & " FROM tblMcores, Wireline_Run_Table, Wireline_Header_Table, tblSidetrack"
      sSQL = sSQL & " WHERE tblMcores.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND Wireline_Header_Table.HoleID = tblSidetrack.HoleID"
      sSQL = sSQL & " AND tblSidetrack.HoleID=" & SqlGUID(g_HoleID)
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            lvar = lvar + 1
            ReDim Preserve sPressureResult(lvar)
            sPressureResult(lvar) = rs.Fields("rec_quality").Value
            
            rs.MoveNext
         Loop
      End If
      
      If UBound(sPressureResult) = 0 Then
         GoTo exit_sub
      End If
'      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,Pretest_Result,COUNT(Pretest_Result) CountResult"
'      sSQL = sSQL & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table, Wireline_Header_Table"
'      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
'      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
'      sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
'      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,"
'      sSQL = sSQL & "          Wireline_Pressure_Data_Table.WRAuto,Pretest_Result"
'      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,rec_quality,COUNT(rec_quality) CountResult"
      sSQL = sSQL & " FROM tblMcores, Wireline_Run_Table, Wireline_Header_Table"
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND tblMcores.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,tblMcores.WRAuto,rec_quality"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lvar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lvar = lvar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lvar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lvar) = rs.Fields("Suite").Value
               sPressureSummary(3, lvar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("rec_quality").Value Then
                  sPressureSummary(3 + iPressureType, lvar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lvar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lvar = 1 To UBound(sPressureResult) + 1
         If lvar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lvar), vbTable.Cell(lRow, lvar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lvar + 1).Range
            
         End If
      Next lvar
      'border
      
      Set vbRange = vbTable.Cell(lRow, 2).Range
      vbRange.Start = vbTable.Cell(lRow, 2).Range.Start
      vbRange.End = vbTable.Rows(lRow).Cells(vbTable.Rows(lRow).Cells.Count).Range.End
      Border vbRange
      
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, UBound(sPressureSummary, 2), UBound(sPressureSummary))
      
      lRow = lRow + 1
      For iPressureType = 1 To UBound(sPressureSummary, 2)
         For lvar = 1 To UBound(sPressureSummary)
            If lvar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lvar + 1, iPressureType) '& " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
               'lVar = lVar + 1
            ElseIf lvar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = " Run " & sPressureSummary(lvar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lvar).Range
               'lVar = lVar + 1
            ElseIf lvar = 3 Then
               '
            Else
               If lvar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               Else
                  DataHeaderText sPressureSummary(lvar, iPressureType), vbTable.Cell(lRow + iPressureType, lvar).Range
               End If
            End If
         
            Border vbTable.Cell(lRow + iPressureType, lvar).Range
         
         Next lvar
      Next
      
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      For lvar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lvar).Width = vbTable.Cell(4, lvar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lvar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lvar).Width = vbTable.Cell(lRow - 1, lvar + 1).Width
         Border vbTable.Cell(lRow, lvar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lvar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lvar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lvar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn

exit_sub:
   Exit Sub
   
End Sub


#If EarlyBind Then
   Public Sub LWDSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub LWDSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sTxt As String
'Dim sCurrWRAuto As String
'Dim lRowData As Long
'Dim sngTemp As Single
Dim sngCut As Single
Dim sngEnd As Single
Dim sngStart As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sCurrWellType As String
Dim lRowData As Long

   On Error GoTo err_handler

   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("LWD_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
'      Set vbRange = vbSection.Range
'      vbRange.Start = vbRange.End
      
'      Set vbTable = Nothing
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'      lRow = 1
'      vbTable.Cell(lRow, 1).Width = sngSectionWidth
'
'      SectionHeaderText oRptObject.HeadingCaption, vbTable.Cell(lRow, 1).Range, iLevel 'CHDR_MWD_FEWD_INTERVAL_SUMMARY
'      Border vbTable.Cell(lRow, 1).Range
      
      sSQL = " SELECT tblSideTrack.WellID,tblSideTrack.WellType,LWD_HEADER.RunNo,LWD_HEADER.ToolString_Desc, "
      sSQL = sSQL & " LWD_HEADER.Comments , BitRunData.DepthIn, BitRunData.DepthOut "
      sSQL = sSQL & " FROM (tblSideTrack INNER JOIN LWD_HEADER ON "
      sSQL = sSQL & "      LWD_HEADER.Hole_ID=tblSideTrack.HoleID) "
      sSQL = sSQL & "     INNER JOIN BitRunData ON LWD_HEADER.BitRun_ID=BitRunData.BitRun_ID "
      sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(g_WellID)
      'sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(g_HoleID)
      sSQL = sSQL & " ORDER BY tblSidetrack.Sidetrack,WellType,DepthIn"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 3, 6)
      lRow = lRow + 1
      
      'Size the columns
      Set oLayer = oRptObject.CLayers(1)
      vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
      vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
      vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
      vbTable.Cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
      vbTable.Cell(lRow, 6).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width - vbTable.Cell(lRow, 5).Width
      
      vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
      vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
      vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
      vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
      vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
      vbTable.Cell(lRow + 1, 6).Width = vbTable.Cell(lRow, 6).Width

      vbTable.Cell(lRow + 2, 1).Width = vbTable.Cell(lRow, 1).Width
      vbTable.Cell(lRow + 2, 2).Width = vbTable.Cell(lRow, 2).Width
      vbTable.Cell(lRow + 2, 3).Width = vbTable.Cell(lRow, 3).Width
      vbTable.Cell(lRow + 2, 4).Width = vbTable.Cell(lRow, 4).Width
      vbTable.Cell(lRow + 2, 5).Width = vbTable.Cell(lRow, 5).Width
      vbTable.Cell(lRow + 2, 6).Width = vbTable.Cell(lRow, 6).Width

      
      'Border the headers
'      vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
'      vbRange.End = vbTable.Range.End
'      Border vbRange
      
      DataHeaderText "Run", vbTable.Cell(lRow, 1).Range
      DataHeaderText "Tool Description", vbTable.Cell(lRow, 2).Range
      DataHeaderText "Start", vbTable.Cell(lRow, 3).Range
      DataHeaderText "End", vbTable.Cell(lRow, 4).Range
      DataHeaderText "Interval", vbTable.Cell(lRow, 5).Range
      DataHeaderText "Comments", vbTable.Cell(lRow, 6).Range
      
      DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 2).Range
      DataHeaderText "Interval", vbTable.Cell(lRow + 1, 3).Range
      DataHeaderText "Interval", vbTable.Cell(lRow + 1, 4).Range
      DataHeaderText "Logged", vbTable.Cell(lRow + 1, 5).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 6).Range
      
      DataHeaderText "", vbTable.Cell(lRow + 2, 1).Range
      DataHeaderText "", vbTable.Cell(lRow + 2, 2).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthIn") & ")", vbTable.Cell(lRow + 2, 3).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthOut") & ")", vbTable.Cell(lRow + 2, 4).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthIn") & ")", vbTable.Cell(lRow + 2, 5).Range
      DataHeaderText "", vbTable.Cell(lRow + 2, 6).Range
      
      lRow = lRow + 2
      'lRow = 5
      lRowData = 0
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1) '6)
         lRow = lRow + 1
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         lRowData = lRow
      End If
      
      'lRowData = lRow
      Do While Not rs.EOF
         
         vbTable.Rows.Add
         lRow = lRow + 1
                  
         If lRowData = 0 Then
            lRowData = lRow
            DataValueText "", vbTable.Cell(lRow, 1).Range
            DataValueText "", vbTable.Cell(lRow, 2).Range
            DataValueText "", vbTable.Cell(lRow, 3).Range
            DataValueText "", vbTable.Cell(lRow, 4).Range
            DataValueText "", vbTable.Cell(lRow, 5).Range
            DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         If rs.Fields("WellType").Value <> sCurrWellType Then
            sCurrWellType = rs.Fields("WellType").Value
            If UCase(sCurrWellType) <> "MAIN" Then
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               vbTable.Rows.Add
               lRow = lRow + 1
               'vbTable.Cell(lRow, 1).Width = sngSectionWidth
               vbTable.Rows(lRow - 1).Cells.Merge
               DataHeaderText sCurrWellType, vbTable.Cell(lRow - 1, 1).Range
               'vbTable.Cell(lRow - 1, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
         End If
         
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
         'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         'vbTable.Rows.Add
         
         'Size the columns
'         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
'         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
'         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
'         vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
'         vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
'         vbTable.Cell(lRow, 6).Width = vbTable.Cell(lRow - 1, 6).Width
         
         If Not IsNull(rs.Fields("RunNo").Value) Then
            'DataValueText rs.Fields("RunNo").Value, vbTable.Cell(lRow, 1).Range
            vbTable.Cell(lRow, 1).Range.Text = rs.Fields("RunNo").Value
         End If
         If Not IsNull(rs.Fields("ToolString_Desc").Value) Then
            'DataValueText rs.Fields("ToolString_Desc").Value, vbTable.Cell(lRow, 2).Range
            vbTable.Cell(lRow, 2).Range.Text = rs.Fields("ToolString_Desc").Value
         End If
         sngStart = 0: sngEnd = 0
         If Not IsNull(rs.Fields("DepthIn").Value) Then
            sngStart = cu.getX("BitRunData", "DepthIn", rs.Fields("DepthIn").Value)
            sTxt = Format(sngStart, "0.0")
            'DataValueText sTxt, vbTable.Cell(lRow, 3).Range
            vbTable.Cell(lRow, 3).Range.Text = sTxt
         End If
         sTxt = sTxt & " - "
         If Not IsNull(rs.Fields("DepthOut").Value) Then
            sngEnd = cu.getX("BitRunData", "DepthOut", rs.Fields("DepthOut").Value)
            sTxt = Format(sngEnd, "0.0")
            'DataValueText sTxt, vbTable.Cell(lRow, 4).Range
            vbTable.Cell(lRow, 4).Range.Text = sTxt
         End If
         
         'sngCut = sngEnd - sngStart
         If Not IsNull(rs.Fields("DepthIn").Value) And (Not IsNull(rs.Fields("DepthOut").Value)) Then
            sngCut = sngEnd - sngStart
            vbTable.Cell(lRow, 5).Range.Text = Format(sngCut, "0.0")
         End If
         
         If Not IsNull(rs.Fields("Comments").Value) Then
            'DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 6).Range
            vbTable.Cell(lRow, 6).Range.Text = rs.Fields("Comments").Value
         'Else
         '   DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         rs.MoveNext
         'lRow = lRow + 1
      Loop
      
      'Border the headings
      vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(3).Range.End
      Border vbRange
      
      'Border the data
      If lRowData <> 0 Then
         vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
         vbRange.End = vbTable.Range.End
         Border vbRange
      End If
      
exit_sub:
   ReleaseObject vbSection
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject rs
   ReleaseObject cu
   ReleaseObject oRptObject
   ReleaseObject oLayer
   Exit Sub
   
err_handler:
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub CoringSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub CoringSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sTxt As String
'Dim sCurrWRAuto As String
'Dim lRowData As Long
Dim sngRecovery As Single
Dim sngCut As Single
Dim sngEnd As Single
Dim sngStart As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim lRowData As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Coring_Summary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
      
'      Set vbTable = Nothing
'      Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
'      lRow = 1
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
'      vbTable.cell(lRow, 1).Width = sngSectionWidth
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
'      Border vbTable.cell(lRow, 1).range
      
      sSQL = "SELECT Core_Header_Table.Core_Date,Core_Header_Table.Core_Number,Core_Header_Table.Start_Depth, "
      sSQL = sSQL & " Core_Header_Table.End_Depth,Core_Header_Table.Recovery_Length,Core_Header_Table.Comments, "
      sSQL = sSQL & " tblSideTrack.WellID,tblSideTrack.WellType "
      sSQL = sSQL & " FROM Core_Header_Table Core_Header_Table INNER JOIN tblSideTrack tblSideTrack ON"
      sSQL = sSQL & "   Core_Header_Table.HoleId = tblSideTrack.HoleId"
      'sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(WellID)
      sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(g_HoleID)
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      lRow = 0
      
      'Set vbRange = vbTable.range
      'vbRange.start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 7)
      lRow = lRow + 1
      
      'Size the columns
      Set oLayer = oRptObject.CLayers(1)
      vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
      vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
      vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
      vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
      vbTable.Cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
      vbTable.Cell(lRow, 6).Width = sngSectionWidth * (oLayer.CComponents(6).WidthPct / 100)
      vbTable.Cell(lRow, 7).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width - vbTable.Cell(lRow, 5).Width - vbTable.Cell(lRow, 6).Width
      
      vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
      vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
      vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
      vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
      vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
      vbTable.Cell(lRow + 1, 6).Width = vbTable.Cell(lRow, 6).Width
      vbTable.Cell(lRow + 1, 7).Width = vbTable.Cell(lRow, 7).Width
      
      'Border the headers
'      vbRange.start = vbTable.Rows(lRow).Cells(lRow).range.start
'      vbRange.end = vbTable.range.end
'      Border vbRange
      
      DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
      DataHeaderText "Core #", vbTable.Cell(lRow, 2).Range
      DataHeaderText "Cored Interval", vbTable.Cell(lRow, 3).Range
      DataHeaderText "Cut", vbTable.Cell(lRow, 4).Range
      DataHeaderText "Recovery", vbTable.Cell(lRow, 5).Range
      DataHeaderText "Recovery", vbTable.Cell(lRow, 6).Range
      DataHeaderText "Comments", vbTable.Cell(lRow, 7).Range
      
      DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 2).Range
      DataHeaderText "(" & cu.Label("Core_Header_Table", "Start_Depth") & ")", vbTable.Cell(lRow + 1, 3).Range
      DataHeaderText "(" & cu.Label("Core_Header_Table", "Start_Depth") & ")", vbTable.Cell(lRow + 1, 4).Range
      DataHeaderText "(" & cu.Label("Core_Header_Table", "Recovery_Length") & ")", vbTable.Cell(lRow + 1, 5).Range
      DataHeaderText "(%)", vbTable.Cell(lRow + 1, 6).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 7).Range
      
      lRow = lRow + 2 'should now be 3
      lRowData = lRow
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1) ' 7)
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 7)
         
         'Size the columns
         vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width
         vbTable.Cell(lRow, 2).Width = vbTable.Cell(lRow - 1, 2).Width
         vbTable.Cell(lRow, 3).Width = vbTable.Cell(lRow - 1, 3).Width
         vbTable.Cell(lRow, 4).Width = vbTable.Cell(lRow - 1, 4).Width
         vbTable.Cell(lRow, 5).Width = vbTable.Cell(lRow - 1, 5).Width
         vbTable.Cell(lRow, 6).Width = vbTable.Cell(lRow - 1, 6).Width
         vbTable.Cell(lRow, 7).Width = vbTable.Cell(lRow - 1, 7).Width
         
         If Not IsNull(rs.Fields("Core_Date").Value) Then
            DataValueText Format(rs.Fields("Core_Date").Value, "dd-Mmm-yyyy"), vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Core_Number").Value) Then
            DataValueText rs.Fields("Core_Number").Value, vbTable.Cell(lRow, 2).Range
         End If
         sTxt = "": sngStart = 0: sngEnd = 0
         If Not IsNull(rs.Fields("Start_Depth").Value) Then
            sngStart = cu.getX("Core_Header_Table", "Start_Depth", rs.Fields("Start_Depth").Value)
            sTxt = sTxt & Format(sngStart, "0.0")
         End If
         sTxt = sTxt & " - "
         If Not IsNull(rs.Fields("End_Depth").Value) Then
            sngEnd = cu.getX("Core_Header_Table", "End_Depth", rs.Fields("End_Depth").Value)
            sTxt = sTxt & Format(sngEnd, "0.0")
         End If
         DataValueText sTxt, vbTable.Cell(lRow, 3).Range
         
         sngCut = sngEnd - sngStart
         DataValueText Format(sngCut, "0.0"), vbTable.Cell(lRow, 4).Range
         
         sngRecovery = 0
         If Not IsNull(rs.Fields("Recovery_Length").Value) Then
            sngRecovery = cu.getX("Core_Header_Table", "Recovery_Length", rs.Fields("Recovery_Length").Value)
            DataValueText Format(sngRecovery, "0.0"), vbTable.Cell(lRow, 5).Range
         End If
         
         If sngCut > 0 Then
            DataValueText Format((sngRecovery / sngCut) * 100, "0.00"), vbTable.Cell(lRow, 6).Range
         Else
            DataValueText "0.00", vbTable.Cell(lRow, 6).Range
         End If
         
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 7).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 7).Range
         End If
         
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
   'Border the header
   vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   Border vbRange
   
   'Border the data
   vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange
      
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Public Sub GeologicalSummary(ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
   Dim vbStyle As Word.style
   Dim wdStyle As Word.style
#Else
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
   Dim vbStyle As Object
   Dim wdStyle As Object
#End If

Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sStyle As String
            
   On Error GoTo err_handler
   

   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'Set vbTable = Nothing
   'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   'SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel 'CHDR_GEOLOGICAL_SUMMARY
   'Border vbTable.Cell(1, 1).Range
   CreateHeading sHeading, iLevel
   'InsertEndOfSection vbSection, vbCrLf
   
   sSQL = "SELECT Geological_Summary "
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin)
      GoTo exit_sub
   End If
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("Geological_Summary").Value) Then
            'DataValueText rsWell.Fields("Geological_Summary").Value, vbTable.Cell(2, 1).Range
            rtfPrint.TextRTF = rs.Fields("Geological_Summary").Value
            rtfPrint.SaveFile g_RWEB_Path & "\RWSumm.rtf", rtfRTF
            'vbTable.Cell(2, 1).Range.InsertFile App.Path & "\RWSumm.rtf"
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End

            ' Style block
            With vbRange
                .End = vbRange.Start + Len(rtfPrint.TextRTF)
                .InsertFile g_RWEB_Path & "\RWSumm.rtf", , False, True
                
'                    sStyle = "RWeb_Body0" & iLevel
'
'                    For Each vbStyle In vbDoc.Styles
'                        If UCase(vbStyle.NameLocal) = UCase(sStyle) Then
'                            Set wdStyle = vbStyle
'                            Exit For
'                        End If
'                    Next
'
'                    If wdStyle Is Nothing Then
'                        ' create s style
'                        Set wdStyle = CreateRWebStyle(sStyle)
'
'                        ' or exit sub
''                        MsgBox "Cannot find style: " & sStyle & " in " & vbDoc.AttachedTemplate.Name & _
''                            ". Geological Summary will not have " & sStyle & " style." & Chr$(13) & " Method: " & Me.Name & ".GeologicalSummary"
''                        Exit Sub
'                    End If
                    
                    StyleName = "RWEB_Body" & Format(iLevel, "00")
                    '.InsertParagraphBefore
                    .style = StyleName
                                
            End With
            
            'vbRange.InsertFile g_RWEB_Path & "\RWSumm.rtf"
            
            ' No need
'            InsertDocument g_RWEB_Path & "\RWSumm.rtf"
            
            Kill g_RWEB_Path & "\RWSumm.rtf"
         Else
         '         DataValueText "", vbTable.Cell(2, 1).Range
         End If
      End If
   End If

exit_sub:
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GeologicalSummary"
    MsgBox Err.number & " " & Err.Description & " at " & Me.Name & ".GeologicalSummary"
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub CuttingsDescriptions(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
   Dim oRow As Word.Row
#Else
   Public Sub CuttingsDescriptions(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
   Dim oRow As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As PDSIUOM.uom
Dim sParentFilter As String
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sTxt As String
Dim sCDAuto As String
Dim sThisCDAuto As String
Dim lBoldLen As Long
Dim lRowData As Long
Dim sngFluro As Single
Dim dTopDepth As Double
Dim dBottomDepth As Double
Dim sComments As String
Dim sDepthFmt As String
Dim sDepthLabel As String
Dim sCurrWellType As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = stdFuncs.CReportObjects("Cuttings_Descriptions")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      ' Get all of the casings for this well
   sSQL = "SELECT WellType,CL.Lithology_pc,CL.Descriptions,CL.Fluorescence, CL.Fluorescence_PC, "
   sSQL = sSQL & " CDH.CDAuto, CDH.Interval_Top_Depth,CDH.Interval_Bottom_Depth,CDH.Calcimetry_Ca,CDH.Calcimetry_mg, "
   sSQL = sSQL & " CDH.Comments," 'CDH.Summary, "
   sSQL = sSQL & " LU_Litho_Dictionary.Long_Desc QualDesc,LU_Litho_Dictionary_1.Long_Desc LithDesc "
   'sSQL = sSQL & " ,tblSideTrack.WellType , Well_Table.Contract_Operator "
   
   sSQL = sSQL & " FROM "
   sSQL = sSQL & "  ((((Cuttings_Lithology_Table CL INNER JOIN Cuttings_Description_Header_Table CDH ON"
sSQL = sSQL & "         CL.CDAuto = CDH.CDAuto)"
sSQL = sSQL & "     LEFT OUTER JOIN LU_Litho_Dictionary ON"
sSQL = sSQL & "         CL.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id)"
sSQL = sSQL & "     INNER JOIN LU_Litho_Dictionary LU_Litho_Dictionary_1 ON"
sSQL = sSQL & "         CL.Lithology = LU_Litho_Dictionary_1.Litho_Id)"
sSQL = sSQL & "     INNER JOIN tblSideTrack ON"
sSQL = sSQL & "         CDH.HoleID = tblSideTrack.HoleID)"
sSQL = sSQL & "     INNER JOIN Well_Table ON"
sSQL = sSQL & "         tblSideTrack.WellID = Well_Table.Seq"
   
'sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlGUID(g_WellID)
sSQL = sSQL & " WHERE CDH.HoleID = " & SqlGUID(g_HoleID)
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""

      If UBound(g_ParentHoles, 2) > 0 Then
          For lvar = 1 To UBound(g_ParentHoles, 2)
               sParentFilter = sParentFilter & " OR ( CDH.HoleID = " & SqlGUID(g_ParentHoles(1, lvar))
               sParentFilter = sParentFilter & " AND CDH.Interval_Bottom_Depth <= " & IIf(IsNull(g_ParentHoles(2, lvar)), 0, cu.storeY("tblSidetrack", "KO_Depth", g_ParentHoles(2, lvar))) & " "
               sParentFilter = sParentFilter & " )"

          Next
      End If

      sSQL = sSQL & sParentFilter
   sSQL = sSQL & " ORDER BY tblSideTrack.WellType ASC, CDH.Interval_Top_Depth ASC, CL.Lithology_pc Desc"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
         
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      'Set vbRange = vbTable.Range
      'vbRange.Start = vbRange.End
      'Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 5)
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
      lRow = 1 'lRow + 1
      
      Set oLayer = oRptObject.CLayers(1)
      
      With vbTable.Rows(lRow)
         'vbTable.Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         'vbTable.Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         'vbTable.Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         'vbTable.Cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         'vbTable.Cell(lRow, 5).Width = sngSectionWidth - vbTable.Cell(lRow, 1).Width - vbTable.Cell(lRow, 2).Width - vbTable.Cell(lRow, 3).Width - vbTable.Cell(lRow, 4).Width
         .Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         .Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         .Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         .Cells(4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         .Cells(5).Width = sngSectionWidth - .Cells(1).Width - .Cells(2).Width - .Cells(3).Width - .Cells(4).Width
               
         'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
         'vbTable.Cell(lRow, 1).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
         'vbTable.Cell(lRow, 1).Borders(wdBorderRight).LineWidth = wdLineWidth050pt
         With .Cells(1).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
         'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
         'vbTable.Cell(lRow, 2).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
         'vbTable.Cell(lRow, 2).Borders(wdBorderRight).LineWidth = wdLineWidth050pt
         With .Cells(2).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
         'vbTable.Cell(lRow, 3).Borders(wdBorderRight).Visible = True
         'vbTable.Cell(lRow, 3).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
         'vbTable.Cell(lRow, 3).Borders(wdBorderRight).LineWidth = wdLineWidth050pt
         With .Cells(3).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
         'vbTable.Cell(lRow, 4).Borders(wdBorderRight).Visible = True
         'vbTable.Cell(lRow, 4).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
         'vbTable.Cell(lRow, 4).Borders(wdBorderRight).LineWidth = wdLineWidth050pt
         With .Cells(4).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
      End With
      
      
'vbTable.Cell(lRow, 1).Select
'vbWord.Selection.InsertRowsBelow 1
vbTable.Rows.Add

      'vbTable.Cell(lRow + 1, 1).Width = vbTable.Cell(lRow, 1).Width
      'vbTable.Cell(lRow + 1, 2).Width = vbTable.Cell(lRow, 2).Width
      'vbTable.Cell(lRow + 1, 3).Width = vbTable.Cell(lRow, 3).Width
      'vbTable.Cell(lRow + 1, 4).Width = vbTable.Cell(lRow, 4).Width
      'vbTable.Cell(lRow + 1, 5).Width = vbTable.Cell(lRow, 5).Width
      
      'Border the header
      'vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
      'vbRange.End = vbTable.Range.End
      'Border vbRange
      
      DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
      DataHeaderText "%", vbTable.Cell(lRow, 2).Range
      DataHeaderText "Lithology / Show Descriptions", vbTable.Cell(lRow, 3).Range
      DataHeaderText "Ca", vbTable.Cell(lRow, 4).Range
      DataHeaderText "Mg", vbTable.Cell(lRow, 5).Range
      
      DataHeaderText "(" & cu.Label("Cuttings_Description_Header_Table", "Interval_Top_Depth") & ")", vbTable.Cell(lRow + 1, 1).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 2).Range
      DataHeaderText "", vbTable.Cell(lRow + 1, 3).Range
      DataHeaderText "(%)", vbTable.Cell(lRow + 1, 4).Range
      DataHeaderText "(%)", vbTable.Cell(lRow + 1, 5).Range
      
      Set vbRange = vbTable.Rows(lRow).Range
      vbRange.End = vbTable.Rows(lRow + 1).Range.End
      'vbRange.Paragraphs.SpaceAfter = 4 '4 points
      'vbRange.ParagraphFormat.SpaceAfter = 4
      vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
      
      lRow = lRow + 2
      lRowData = lRow
      
      sComments = ""
      
      sDepthLabel = cu.Label("Cuttings_Description_Header_Table", "Interval_Top_Depth")
      If StrComp(sDepthLabel, "ft", vbTextCompare) = 0 Then
         sDepthFmt = "0"
      Else
         sDepthFmt = "0.0"
      End If
      sDepthLabel = " (" & sDepthLabel & ")"
      
      sCurrWellType = ""
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
         'vbTable.Cell(lRow - 1, 1).Select
         'vbWord.Selection.InsertRowsBelow 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         Set oRow = vbTable.Rows.Add '(oRow)
         
         DataValueText "", oRow.Cells(1).Range
         oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         oRow.Cells(1).LeftPadding = 0
         oRow.Cells(1).RightPadding = 0

         DataValueText "", oRow.Cells(2).Range
         oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         DataValueText "", oRow.Cells(3).Range
         oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         DataValueText "", oRow.Cells(4).Range
         oRow.Cells(4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         DataValueText "", oRow.Cells(5).Range
         oRow.Cells(5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         'If rs.RecordCount > 1 Then
         '   vbWord.Selection.InsertRowsBelow rs.RecordCount - 1
         '   vbWord.Selection.Rows.Add
         'End If
      Else
         'Create empty row
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
'         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
'
'         'Size the columns
'         vbTable.Rows(lRow).Cells(1).Width = vbTable.Rows(lRow - 1).Cells(1).Width
'         vbTable.Rows(lRow).Cells(2).Width = vbTable.Rows(lRow - 1).Cells(2).Width
'         vbTable.Rows(lRow).Cells(3).Width = vbTable.Rows(lRow - 1).Cells(3).Width
'         vbTable.Rows(lRow).Cells(4).Width = vbTable.Rows(lRow - 1).Cells(4).Width
'         vbTable.Rows(lRow).Cells(5).Width = vbTable.Rows(lRow - 1).Cells(5).Width

'         vbTable.Cell(lRow - 1, 1).Select
'         vbWord.Selection.InsertRowsBelow (1)
         vbTable.Rows.Add
      End If
      
      sCDAuto = ""
      
'Dim dtStart As Date
'Dim dtNow As Date
'Dim dtLast As Date
'Dim sProcTxt As String
'
'Dim lTickNow
'Dim lTickLast

'x      dtStart = Now
'x      dtLast = Now
      
'x      lTickLast = GetTickCount
      
      Do While Not rs.EOF
         'dtNow = Now
'x         lTickLast = lTickNow
'x         lTickNow = GetTickCount
         
'x         sProcTxt = lRow
         
'         lblProcessDetail.Caption = sProcTxt & " - " & (lTickNow - lTickLast) & " (ticks)" '& DateDiff("s", dtNow, dtLast) & "s"
'         lblProcessDetail.Refresh
         'dtLast = dtNow
         
         If bUserPressedCancel Then
            Exit Do
         End If
       'x  vbTable.Rows(lRow - 1).Cells(1).Select
         'vbTable.rows(lRow).Cells(1).Select
         'vbTable.rows(lRow).Select
    'x     vbTable.Cell(lRow - 1, 1).Select
         'vbRange.Insert
    'x     vbWord.selection.insertrowsbelow (1)
      
         'vbWord.selection.insertrowsbelow rs.RecordCount
         'Set vbRange = vbTable.Range
         'vbRange.Start = vbRange.End
         If lRow <> lRowData Then
            Set oRow = vbTable.Rows.Add '(oRow)
         End If
         'Set oRow = vbTable.Rows(lRow)
        
         sThisCDAuto = rs.Fields("CDAuto").Value
         
         If sCDAuto <> sThisCDAuto Then
            'Need to add comments
            If sComments <> "" Then
               oRow.Cells(3).Range.Text = sComments
               Set oRow = vbTable.Rows.Add '(oRow)
               lRow = lRow + 1
            End If
         End If
         
         If sCurrWellType <> rs.Fields("WellType").Value Then
            'Need to add Hole grouping
            
            'Add blank
            Set oRow = vbTable.Rows.Add '(oRow)
            lRow = lRow + 1
            
            sCurrWellType = rs.Fields("WellType").Value
            'oRow.Cells(1).range.Text = sCurrWellType
            DataHeaderText sCurrWellType, oRow.Cells(1).Range
            oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            
            Set oRow = vbTable.Rows.Add '(oRow)
            DataValueText "", oRow.Cells(1).Range
            oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            lRow = lRow + 1
         End If
         
        With oRow
         
            
         
         If sCDAuto <> sThisCDAuto Then
            'If lRow <> lRowData Then
              'x vbTable.Rows(lRow - 1).range.ParagraphFormat.SpaceAfter = 8
            'End If
         
            'Need to add comments
'            If sComments <> "" Then
'               oRow.Cells(3).Range.Text = sComments
'               Set oRow = vbTable.Rows.Add '(oRow)
'               lRow = lRow + 1
'            End If
            
            'If Not IsNull(rs.Fields("Interval_Top_Depth").Value) Then
               'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
               dTopDepth = cu.getX("Cuttings_Description_Header_Table", "Interval_Top_Depth", rs.Fields("Interval_Top_Depth").Value)
               dBottomDepth = cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", rs.Fields("Interval_Bottom_Depth").Value)
               'cu.getX("Cuttings_Description_Header_Table", "Interval_Bottom_Depth", rs.Fields("Interval_Bottom_Depth").Value)
         lblProcessDetail.Caption = "Depth " & Format$(dTopDepth, sDepthFmt) & sDepthLabel
         'lblProcessDetail.Refresh
               sTxt = Format$(dTopDepth, sDepthFmt)
               sTxt = sTxt & " - " & Format$(dBottomDepth, sDepthFmt)
               
               'If Not (lRow = lRowData) Then
                  .Cells(1).Range.Text = sTxt
               'Else
               '   DataValueText sTxt, oRow.Cells(1).Range
               '   oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               'End If
            'Else
               'If Not (lRow = lRowData) Then
             '     oRow.Cells(1).Range.Text = ""
               'Else
               '   DataValueText "", oRow.Cells(1).Range
               '   oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               'End If
            'End If
         'Else
          'x  oRow.Cells(1).Range.Text = ""
         End If
         
         'If Not IsNull(rs.Fields("Lithology_pc").Value) Then
            'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
            'If Not (lRow = lRowData) Then
               .Cells(2).Range.Text = Format(rs.Fields("Lithology_pc").Value, "0.0")
            'Else
            '   DataValueText Format(rs.Fields("Lithology_pc").Value, "0.0"), oRow.Cells(2).Range
            '   oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            'End If
         'Else
            'If Not (lRow = lRowData) Then
         '      oRow.Cells(2).Range.Text = ""
            'Else
            '   DataValueText "", oRow.Cells(2).Range
            '   oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            'End If
         'End If
         
         sTxt = ""
         If Not IsNull(rs.Fields("Descriptions").Value) Then
            'DataValueText rs.Fields("Descriptions").Value, vbTable.Cell(lRow, 3).Range
            If Not IsNull(rs.Fields("QualDesc").Value) Then
               sTxt = UCase(rs.Fields("QualDesc").Value) & " "
            End If
            'If Not IsNull(rs.Fields("LithDesc").Value) Then
               sTxt = sTxt & UCase(rs.Fields("LithDesc").Value) & ":  "
            'End If
            'lBoldLen = Len(sTxt)
            
            sTxt = sTxt & rs.Fields("Descriptions").Value & ""
            'If Not (lRow = lRowData) Then
            '   oRow.Cells(3).Range.Text = sTxt
            'Else
               'DataValueText sTxt, oRow.cells(3).range
            '   .Cells(3).Range.Text = sTxt
            'End If
            
'            Set vbRange = oRow.Cells(3).Range
            'vbRange.Start = oRow.Cells(3).Range.Start
'            vbRange.End = vbRange.Start + lBoldLen
            'oRow.Cells(3).Range.End = oRow.Cells(3).Range.Start + lBoldLen
            'oRow.Cells(3).Range.Bold = True
'            vbRange.Bold = True
         'Else
            'If Not (lRow = lRowData) Then
         '      oRow.Cells(3).Range.Text = ""
            'Else
            '   DataValueText "", oRow.Cells(3).Range
            'End If
         End If
         .Cells(3).Range.Text = sTxt

         If sCDAuto <> sThisCDAuto Then
            'If Not IsNull(rs.Fields("Calcimetry_Ca").Value) Then
               'If Not (lRow = lRowData) Then
                  .Cells(4).Range.Text = Format(rs.Fields("Calcimetry_Ca").Value, "0.0")
               'Else
               '   DataValueText Format(rs.Fields("Calcimetry_Ca").Value, "0.0"), oRow.Cells(4).Range
               'End If
            'Else
               'If Not (lRow = lRowData) Then
                'x  oRow.cells(4).range.Text = ""
               'Else
               '   DataValueText "", oRow.Cells(4).Range
               '   oRow.Cells(4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               'End If
            'End If
            
            'If Not IsNull(rs.Fields("Calcimetry_mg").Value) Then
               'If Not (lRow = lRowData) Then
                  .Cells(5).Range.Text = Format(rs.Fields("Calcimetry_mg").Value, "0.0")
               'Else
               '   DataValueText Format(rs.Fields("Calcimetry_mg").Value, "0.0"), oRow.Cells(5).Range
               'End If
            'Else
               'If Not (lRow = lRowData) Then
                'x  oRow.cells(5).range.Text = ""
               'Else
               '   DataValueText "", oRow.Cells(5).Range
               '   oRow.Cells(5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               'End If
            'End If
         'Else
            'DataValueText "", oRow.Cells(4).Range
            'DataValueText "", oRow.Cells(5).Range
          'x  oRow.cells(4).range.Text = ""
          'x  oRow.cells(5).range.Text = ""
         End If
         
         'If lRow = lRowData Then
         '   oRow.Range.ParagraphFormat.SpaceAfter = 4
         'End If
        
        End With
         
         sngFluro = rs.Fields("Fluorescence_PC").Value
         If sngFluro <> 0 Then
            lRow = lRow + 1
            
          '  vbTable.Cell(lRow - 1, 1).Select
            'vbRange.Insert
          '  vbWord.Selection.InsertRowsBelow (1)
            
            'Set vbRange = vbTable.Range
            'vbRange.Start = vbRange.End
          '  Set oRow = vbTable.Rows(lRow)
            Set oRow = vbTable.Rows.Add '(oRow)
         
            
            'DataValueText rs.Fields("Descriptions").Value, vbTable.Cell(lRow, 3).Range
            sTxt = ""
            If sngFluro > 0.1 Then
               sTxt = "FLUORESCENCE : (" & Format(sngFluro) & "%)"
            ElseIf sngFluro = 0.1 Then
               sTxt = "FLUORESCENCE : (Trace)"
            Else
               sTxt = "FLUORESCENCE : (Nil Direct)"
            End If
            
            oRow.Cells(3).Range.Text = sTxt
            'Else
            '   DataValueText sTxt, oRow.Cells(3).Range
            'End If
            
            'Set vbRange = oRow.Cells(3).Range
            'vbRange.End = vbRange.Start + lBoldLen
            'vbRange.Bold = True
            
            'oRow.Range.ParagraphFormat.SpaceAfter = 4
            
         End If
         sCDAuto = sThisCDAuto 'rs.Fields("CDAuto").Value
         
         If Not IsNull(rs.Fields("Comments").Value) Then
            sComments = Trim$(rs.Fields("Comments").Value)
         Else
            sComments = ""
         End If
         
         rs.MoveNext
         lRow = lRow + 1
         
         DoEvents
      Loop
      
      If bUserPressedCancel Then
         GoTo exit_sub
      End If
      
      'Need to add comments
      If sComments <> "" Then
         Set oRow = vbTable.Rows.Add '(oRow)
         lRow = lRow + 1
         oRow.Cells(3).Range.Text = sComments
      End If
      
      'Border the Header
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      Border vbRange
      'vbRange.Select
      vbTable.Rows(lRowData - 2).HeadingFormat = True
      vbTable.Rows(lRowData - 1).HeadingFormat = True
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
exit_sub:
   ReleaseObject vbTable
   ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject rs
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


Private Sub InsertDocument(ByVal sDocPath As String)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
#End If
Dim bTryAgain As Boolean

   bTryAgain = False
   
   On Error GoTo err_handler

   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   'vbRange.Start = vbSection.Range.End
   'vbRange.End = vbSection.Range.End
   
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
'   Border vbTable.Cell(1, 1).Range
   
   vbRange.InsertFile sDocPath, , False 'True
   
'   InsertEndOfSection vbSection, vbCrLf
'   vbRange.Select
   
   GoTo exit_sub
   
TryAgain:
   bTryAgain = True
    On Error GoTo err_handler

Dim sVar As String
Dim lvar As Long
Dim sNewFile As String
Dim lErrCode As Long
Dim sShare As String
Dim sRootKey As String
Dim hKey As Long
Dim bExitFlag As Boolean
Dim szValue As String
Dim szValueName As String
Dim cchValueName As Long
Dim dwValueType As Long
Dim dwValueSize As Long
Dim i As Double
Dim bFirstLoop As Boolean
Dim stPath As String
Dim sRet As String
Dim sLocalPath As String
Dim bRet As Boolean

        If Left$(sDocPath, 2) = "\\" Then
            sNewFile = Mid(sDocPath, 3)
                
            sVar = String$(255, 0) 'computerName
            lvar = Len(sVar) 'lComputerName
            lErrCode = GetComputerName(sVar, lvar)
            If lErrCode <> 1 Then
                'Unable to find computer network name or networked drive path
                GoTo exit_sub
            End If
            
            
            sVar = Trim(Left$(sVar, InStr(sVar, vbNullChar) - 1))
            If InStr(1, sNewFile, sVar) = 1 Then
                sNewFile = Mid$(sNewFile, Len(sVar) + 2)
                
                lvar = InStr(1, sNewFile, "\")
                If lvar > 0 Then
                    sShare = Left$(sNewFile, lvar - 1)
                    sNewFile = Mid$(sNewFile, lvar)

                    sLocalPath = ""

                    sRootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
                    lvar = RegOpenKey(HKEY_LOCAL_MACHINE, sRootKey, hKey)
                    If lvar <> 0 Then
                        GoTo exit_sub
                    
                    End If
                    
                    bFirstLoop = True
                    bExitFlag = False
                    Do Until bExitFlag
                        szValueName = String$(1024, 0)
                        cchValueName = Len(szValueName)
                        szValue = String$(500, 0)
                        dwValueSize = Len(szValue)
                        
                        lvar = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, dwValueType, szValue, dwValueSize)
                        If lvar <> 0 Then
                            If Not bFirstLoop Then
                                bExitFlag = True
                            Else
                                i = -1
                                bFirstLoop = False
                            End If
                        Else
                            If UCase(Left$(szValueName, cchValueName)) = UCase(sShare) Then
                                sLocalPath = GetPath(szValue)
                                bRet = True
                                bExitFlag = True
                            End If
                            
                            i = i + 1
                        End If
                    Loop
                    
                    If sLocalPath <> "" Then
                        sLocalPath = sLocalPath & sNewFile
                        'execute the passed operation
                         'success = ShellExecute(hWndDesk, sTopic, sLocalPath, sParams, sDirectory, nShowCmd)
                        vbRange.InsertFile sLocalPath, , True
'                        InsertEndOfSection vbSection, vbCrLf
                    End If
                End If
            End If
        End If
   
exit_sub:
   ReleaseObject vbSection
   ReleaseObject vbTable
   ReleaseObject vbRange
   Exit Sub
   
err_handler:
   If Err.number = 5152 Then
      If Not bTryAgain Then
         GoTo TryAgain
      End If
   End If
'   LogError Err.Number, Err.Description, Me.Name & ".InsertDocument"
   Resume exit_sub

End Sub


Public Sub InsertFigure(ByVal sDocPath As String, ByVal sCaption As String)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim oInlineShape As Word.InlineShape
   Dim vbRange As Word.Range
#Else
   Dim vbSection As Object
   Dim oInlineShape As Object
   Dim vbRange As Object
#End If
Dim bTryAgain As Boolean

   bTryAgain = False
   
   On Error GoTo err_handler

   If Trim$(sDocPath) = "" Then Exit Sub
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
'   Border vbTable.Cell(1, 1).Range
   
   'vbRange.InsertFile sDocPath, , True
   'vbRange.Shapes(0).AddPicture sDocPath, False, False
   'Set oShape = vbdoc.Shapes.AddPicture(sDocPath, LinkToFile:=False, SaveWithDocument:=True)
   'vbRange.ShapeRange
   Set oInlineShape = vbRange.InlineShapes.AddPicture(sDocPath, LinkToFile:=False, SaveWithDocument:=True)
   oInlineShape.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   GoTo PutCaption
   
TryAgain:
   bTryAgain = True
    On Error GoTo err_handler

Dim sVar As String
Dim lvar As Long
Dim sNewFile As String
Dim lErrCode As Long
Dim sShare As String
Dim sRootKey As String
Dim hKey As Long
Dim bExitFlag As Boolean
Dim szValue As String
Dim szValueName As String
Dim cchValueName As Long
Dim dwValueType As Long
Dim dwValueSize As Long
Dim i As Double
Dim bFirstLoop As Boolean
Dim stPath As String
Dim sRet As String
Dim sLocalPath As String
Dim bRet As Boolean

        If Left$(sDocPath, 2) = "\\" Then
            sNewFile = Mid(sDocPath, 3)
                
            sVar = String$(255, 0) 'computerName
            lvar = Len(sVar) 'lComputerName
            lErrCode = GetComputerName(sVar, lvar)
            If lErrCode <> 1 Then
                'Unable to find computer network name or networked drive path
                GoTo exit_sub
            End If
            
            
            sVar = Trim(Left$(sVar, InStr(sVar, vbNullChar) - 1))
            If InStr(1, sNewFile, sVar) = 1 Then
                sNewFile = Mid$(sNewFile, Len(sVar) + 2)
                
                lvar = InStr(1, sNewFile, "\")
                If lvar > 0 Then
                    sShare = Left$(sNewFile, lvar - 1)
                    sNewFile = Mid$(sNewFile, lvar)

                    sLocalPath = ""

                    sRootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
                    lvar = RegOpenKey(HKEY_LOCAL_MACHINE, sRootKey, hKey)
                    If lvar <> 0 Then
                        GoTo exit_sub
                    
                    End If
                    
                    bFirstLoop = True
                    bExitFlag = False
                    Do Until bExitFlag
                        szValueName = String$(1024, 0)
                        cchValueName = Len(szValueName)
                        szValue = String$(500, 0)
                        dwValueSize = Len(szValue)
                        
                        lvar = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, dwValueType, szValue, dwValueSize)
                        If lvar <> 0 Then
                            If Not bFirstLoop Then
                                bExitFlag = True
                            Else
                                i = -1
                                bFirstLoop = False
                            End If
                        Else
                            If UCase(Left$(szValueName, cchValueName)) = UCase(sShare) Then
                                sLocalPath = GetPath(szValue)
                                bRet = True
                                bExitFlag = True
                            End If
                            
                            i = i + 1
                        End If
                    Loop
                    
                    If sLocalPath <> "" Then
                        sLocalPath = sLocalPath & sNewFile
                        'execute the passed operation
                         'success = ShellExecute(hWndDesk, sTopic, sLocalPath, sParams, sDirectory, nShowCmd)
                        Set oInlineShape = vbRange.InlineShapes.AddPicture(sLocalPath, LinkToFile:=False, SaveWithDocument:=True)
                        oInlineShape.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                    End If
                End If
            End If
        End If
'    End If
  
  'This is optional. Uncomment the three lines
  'below to have the "Open With.." dialog appear
  'when the ShellExecute API call fails
'  If success = SE_ERR_NOASSOC Then
'     Call Shell("rundll32.exe shell32.dll,OpenAs_RunDLL " & sFile, vbNormalFocus)
'     RunShellExecute = True
'  Else
'     If success > SE_ERR_MAX Then RunShellExecute = True
'  End If

   'Set vbRange = vbSection.Range
   'vbRange.Start = vbRange.End
   'vbRange.InsertCaption wdCaptionFigure, Title:=" " & sDocPath, Position:=wdCaptionPositionBelow '"Figure Me"
PutCaption:
   If Not (oInlineShape Is Nothing) Then
      If Not bInTitlePage Then
         oInlineShape.Range.InsertCaption wdCaptionFigure, Title:=": " & sCaption, Position:=wdCaptionPositionBelow
      End If
   
      InsertEndOfSection vbSection, vbCrLf
      'vbRange.Select
   End If
   
exit_sub:
   ReleaseObject vbSection
   ReleaseObject oInlineShape
   ReleaseObject vbRange
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".InsertFigure"
   If Err.number = 5152 Then
      If Not bTryAgain Then
         GoTo TryAgain
      End If
   End If
   Resume exit_sub

End Sub


'Private Sub InsertSection(ByVal sSectionName As String, ByVal bStartNewPage As Boolean, ByVal bOrientationLandscape As Boolean, Optional ByVal iLevel As Long = 1)
Private Sub InsertSection(ByVal oSection As CSection, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
   Dim oInlineShape As Word.InlineShape
#Else
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
   Dim oInlineShape As Object
#End If
'Dim sngLeft As Single
'Dim sngRight As Single
'Dim sngTop As Single
'Dim sngBottom As Single
Dim bOrientChange As Boolean
Dim lNewOrientation As Long

   On Error GoTo err_handler

   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   bOrientChange = False
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'If bStartNewPage Then
   If oSection.StartNewPage Then
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      vbRange.InsertBreak wdSectionBreakNextPage
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)

      If oSection.OrientationLandscape Then
         If vbSection.PageSetup.Orientation <> wdOrientLandscape Then
'            sngLeft = vbSection.PageSetup.LeftMargin
'            sngRight = vbSection.PageSetup.RightMargin
'            sngTop = vbSection.PageSetup.TopMargin
'            sngBottom = vbSection.PageSetup.BottomMargin
            bOrientChange = True
            lNewOrientation = wdOrientLandscape
         End If
      Else
         If vbSection.PageSetup.Orientation <> wdOrientPortrait Then
            bOrientChange = True
            lNewOrientation = wdOrientPortrait
         End If
      End If
      
      'Set vbRange = vbSection.Range
      'vbRange.Start = vbRange.End
   Else
      If oSection.OrientationLandscape Then
         If vbSection.PageSetup.Orientation <> wdOrientLandscape Then
            bOrientChange = True
            lNewOrientation = wdOrientLandscape
         End If
      Else
         If vbSection.PageSetup.Orientation <> wdOrientPortrait Then
            bOrientChange = True
            lNewOrientation = wdOrientPortrait
         End If
      End If
   End If


   If bOrientChange Or oSection.StartNewPage Then
      With vbSection.PageSetup
         .Orientation = lNewOrientation
      
'         .LeftMargin = sngLeftMargin 'sngBottom
'         .TopMargin = sngTopMargin 'sngLeft
'         .RightMargin = sngRightMargin 'sngTop
'         .BottomMargin = sngBottomMargin 'sngRight
         
         If oSection.Unit = 0 Then
            .LeftMargin = vbWord.CentimetersToPoints(oSection.MarginLeft)
            .TopMargin = vbWord.CentimetersToPoints(oSection.MarginTop)
            .RightMargin = vbWord.CentimetersToPoints(oSection.MarginRight)
            .BottomMargin = vbWord.CentimetersToPoints(oSection.MarginBottom)
         Else
            .LeftMargin = vbWord.InchesToPoints(oSection.MarginLeft)
            .TopMargin = vbWord.InchesToPoints(oSection.MarginTop)
            .RightMargin = vbWord.InchesToPoints(oSection.MarginRight)
            .BottomMargin = vbWord.InchesToPoints(oSection.MarginBottom)
         End If
      End With
   End If
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   SectionHeaderText sSectionName, vbTable.Cell(1, 1).Range, iLevel
'   Border vbTable.Cell(1, 1).Range
'
'   InsertEndOfSection vbSection, vbCrLf
   
exit_sub:
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".InsertFigure"
   Resume exit_sub
Resume
End Sub


Public Sub CreateTOCHeading(ByVal sHeading As String) ', Optional ByVal iLevel As Long = 1, Optional ByVal WidthPct As Single = -1)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Dim vbSection As Object
'   Dim vbTable As Object
   Dim vbRange As Object
#End If

Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler

   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'
'   With vbSection.PageSetup
'      vbTable.Cell(1, 1).Width = (.PageWidth - .LeftMargin - .RightMargin)
'   End With
'
'   'SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
'   vbTable.Cell(1, 1).Range.style = "RWEB_TOCHeader"
'   vbTable.Cell(1, 1).Range.Text = sHeading
'
'   Border vbTable.Cell(1, 1).Range
   
    With vbRange
      .style = "RWEB_TOCHeader"
      .Text = sHeading
   End With
   
   InsertEndOfSection vbSection, vbCrLf
   
exit_sub:
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".CreateHeading"
   Resume exit_sub
End Sub


Public Sub CreateHeading(ByVal sHeading As String, Optional ByVal iLevel As Long = 1, Optional ByVal WidthPct As Single = -1)
#If EarlyBind Then
   Dim vbSection As Word.Section
'   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Dim vbSection As Object
'   Dim vbTable As Object
   Dim vbRange As Object
#End If

Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler

   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
'
'   If WidthPct <> -1 Then
'      vbTable.cell(1, 1).Width = WidthPct
'   Else
'      vbTable.cell(1, 1).Width = (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin) 'WidthPct
'   End If
'   SectionHeaderText sHeading, vbTable.cell(1, 1).range, iLevel
'   Border vbTable.cell(1, 1).range
   
   
   SectionHeaderText sHeading, vbRange, iLevel
   
   InsertEndOfSection vbSection, vbCrLf
   
exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbSection
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".CreateHeading"
   Resume exit_sub
End Sub


Public Sub DrillingSummary(ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
   Dim vbStyle As Word.style
   Dim wdStyle As Word.style
#Else
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
   Dim vbStyle As Object
   Dim wdStyle As Object
#End If

Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sStyle As String

   On Error GoTo err_handler
   

   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'Set vbTable = Nothing
   'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   'SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel 'CHDR_OPERATIONS_DRILLING_SUMMARY
   CreateHeading sHeading, iLevel
   'Border vbTable.Cell(1, 1).Range
   
   'InsertEndOfSection vbSection, vbCrLf
   
   sSQL = "SELECT Drilling_Summary "  'Geological_Summary
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(g_WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("Drilling_Summary").Value) Then
         
            'DataValueText rsWell.Fields("Drilling_Summary").Value, vbTable.Cell(2, 1).Range
            rtfPrint.TextRTF = rs.Fields("Drilling_Summary").Value
            rtfPrint.SaveFile g_RWEB_Path & "\RWSumm.rtf", rtfRTF
            'vbTable.Cell(2, 1).Range.InsertFile App.Path & "\RWSumm.rtf"
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
            
            ' Style block
            With vbRange
                .End = vbRange.Start + Len(rtfPrint.TextRTF)
                .InsertFile g_RWEB_Path & "\RWSumm.rtf", , False, True
                
'                    sStyle = "RWeb_Body0" & iLevel
'
'                    For Each vbStyle In vbDoc.Styles
'                        If UCase(vbStyle.NameLocal) = UCase(sStyle) Then
'                            Set wdStyle = vbStyle
'                            Exit For
'                       End If
'                    Next
'
'                    If wdStyle Is Nothing Then
'                        ' create s style
'                        Set wdStyle = CreateRWebStyle(sStyle)
'
'                        ' or exit sub
''                        MsgBox "Cannot find style: " & sStyle & " in " & vbDoc.AttachedTemplate.Name & _
''                            ". Drilling Summary will not have " & sStyle & " style." & Chr$(13) & " Method: " & Me.Name & ".DrillingSummary"
''                        Exit Sub
'                    End If
                    
                    StyleName = "RWEB_Body" & Format(iLevel, "00")
                    '.InsertParagraphBefore
                    .style = StyleName
                                
            End With
            
            DoEvents
'            vbRange.InsertFile g_RWEB_Path & "\RWSumm.rtf", , True
            
            ' No need
'            InsertDocument g_RWEB_Path & "\RWSumm.rtf"

            Kill g_RWEB_Path & "\RWSumm.rtf"
         Else
         '         DataValueText "", vbTable.Cell(2, 1).Range
         End If
      End If
   End If

exit_sub:
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".DrillingSummary"
   MsgBox Err.number & " " & Err.Description & " at " & Me.Name & ".DrillingSummary"
   Resume exit_sub
End Sub

#If EarlyBind Then
Public Function CreateRWebStyle(ByVal style As String, Optional ByVal iLevel As Long = 1) As Word.style
#Else
Public Function CreateRWebStyle(ByVal style As String, Optional ByVal iLevel As Long = 1) As Object
#End If

#If EarlyBind Then
    Dim wdStyle As Word.style
#Else
    Dim wdStyle As Object
#End If

    On Error GoTo err_handler:
    
    Set wdStyle = vbDoc.Styles.Add(style, 1)
    
    On Error Resume Next
    wdStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
    wdStyle.basestyle = ""
    
    On Error GoTo err_handler:
    
    wdStyle.AutomaticallyUpdate = False
    With wdStyle.Font
        .Name = "Times New Roman"
        .Size = 12
        .Bold = False
        .Italic = False
        .Underline = 0 'wdUnderlineNone
        .UnderlineColor = -16777216 'wdColorAutomatic
        .Strikethrough = False
        .DoubleStrikeThrough = False
        .Outline = False
        .Emboss = False
        .Shadow = False
        .Hidden = False
        .SmallCaps = False
        .AllCaps = False
        .Color = -16777216 'wdColorAutomatic
        .Engrave = False
        .Superscript = False
        .Subscript = False
        .Scaling = 100
        .Kerning = 16
        .Animation = 0 'wdAnimationNone
    End With
    With wdStyle.ParagraphFormat
'        .LeftIndent = InchesToPoint(iLevel / 2)    ' Paragraph indentation will be provided by style
        .RightIndent = 0
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfter = 0
        .SpaceAfterAuto = False
        .LineSpacingRule = 0 'wdLineSpaceSingle
        .Alignment = 0 'wdAlignParagraphLeft
        .WidowControl = True
        .KeepWithNext = False
        .KeepTogether = False
        .PageBreakBefore = False
        .NoLineNumber = False
        .Hyphenation = True
        .FirstLineIndent = 0
        .OutlineLevel = 10 'wdOutlineLevelBodyText
        .CharacterUnitLeftIndent = 0
        .CharacterUnitRightIndent = 0
        .CharacterUnitFirstLineIndent = 0
        .LineUnitBefore = 0
        .LineUnitAfter = 0
    End With
    With wdStyle
        .NoSpaceBetweenParagraphsOfSameStyle = False
        .ParagraphFormat.TabStops.ClearAll
        .LanguageID = 1033  'wdEnglishUS
        .NoProofing = False
        .Frame.Delete
    End With
    With wdStyle.ParagraphFormat
        With .Shading
            .texture = 0 'wdTextureNone
            .ForegroundPatternColor = -16777216 'wdColorAutomatic
            .BackgroundPatternColor = -16777216 'wdColorAutomatic
        End With
        .Borders(wdBorderLeft).LineStyle = 0 'wdLineStyleNone
        .Borders(wdBorderRight).LineStyle = 0 'wdLineStyleNone
        .Borders(wdBorderTop).LineStyle = 0 'wdLineStyleNone
        .Borders(wdBorderBottom).LineStyle = 0 'wdLineStyleNone
        With .Borders
            .DistanceFromTop = 1
            .DistanceFromLeft = 4
            .DistanceFromBottom = 1
            .DistanceFromRight = 4
            .Shadow = False
        End With
    End With

    Set CreateRWebStyle = wdStyle

exit_function:
   Exit Function
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".DrillingSummary"
   MsgBox Err.number & " " & Err.Description & " at " & Me.Name & ".CreateRWebStyle"
   Resume exit_function
   
End Function

Private Function InchesToPoint(ByVal number As Double)
    InchesToPoint = number * 72
End Function

Public Sub DiscussionSummary(ByVal szDisTypeID As String, ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
#If EarlyBind Then
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
   Dim vbStyle As Word.style
   Dim wdStyle As Word.style
#Else
   Dim vbSection As Object
   Dim vbTable As Object
   Dim vbRange As Object
   Dim vbStyle As Object
   Dim wdStyle As Object
#End If

Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sStyle As String
Dim containList As Boolean
Dim oListTemplate As Object
Dim j As Integer


   On Error GoTo err_handler
   
containList = False
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'Set vbTable = Nothing
   'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   'SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel 'CHDR_OPERATIONS_DRILLING_SUMMARY
'   CreateHeading sHeading, iLevel
   'Border vbTable.Cell(1, 1).Range
   
   'InsertEndOfSection vbSection, vbCrLf
   
   sSQL = "SELECT DiscussTxt "
   sSQL = sSQL & " FROM  Discuss "
   sSQL = sSQL & " WHERE HoleID = " & SqlGUID(g_HoleID)
   sSQL = sSQL & " AND DisTypeID = " & SqlGUID(Mid$(szDisTypeID, 6))
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("DiscussTxt").Value) Then
            'DataValueText rsWell.Fields("Drilling_Summary").Value, vbTable.Cell(2, 1).Range
            rtfPrint.TextRTF = rs.Fields("DiscussTxt").Value
            
            rtfPrint.SaveFile g_RWEB_Path & "\RWSumm.rtf", rtfRTF
            
            'vbTable.Cell(2, 1).Range.InsertFile App.Path & "\RWSumm.rtf"
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
            
            'moved to SetupDocumentStyles sub
            ' Style block
            
            With vbRange
                .End = vbRange.Start + Len(rtfPrint.Text)
                .InsertFile g_RWEB_Path & "\RWSumm.rtf", , False, True
                '.InsertAfter rtfPrint.Text
                StyleName = "RWEB_Body" & Format(iLevel, "00")
                .style = StyleName
            End With
            DoEvents
                
            Kill g_RWEB_Path & "\RWSumm.rtf"
         Else
         '         DataValueText "", vbTable.Cell(2, 1).Range
         End If
      End If
   End If

exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".DiscussionSummary"
   Resume exit_sub
End Sub

Private Sub SetUpDocumentStyles()
#If EarlyBind Then
   Dim vbStyle As Word.style
   Dim vbStyleNoHeader As Word.style
#Else
   Dim vbStyle As Object
   Dim vbStyleNoHeader As Object
#End If

Dim lvar As Long

   On Error GoTo err_handler
   
   'Set up font styles
   '===================
   
   BuildStyleList
   
'prgReport.Value = 1
ShowProgress 1, "Font Styles - Section Headers"

    StyleName = "RWEB_TOCHeader"
    If Not IsStyleExists(StyleName) Then
        Set vbStyle = vbDoc.Styles.Add(StyleName)
        With vbStyle
        'vbStyle.Type
        '.BaseStyle = "Heading 1"
      
        On Error Resume Next
            vbStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
        On Error GoTo err_handler
        .Font.Name = "Arial"
      .Font.Bold = True
      .Font.Italic = False
      'On Error Resume Next
      .Font.Size = 9
      '.Font.Size = vbDoc.Styles("Heading 1").Font.Size
      .ParagraphFormat.SpaceBefore = 1
      .ParagraphFormat.SpaceAfter = 1
   End With
   End If
   
   For lvar = 1 To 9
    StyleName = "RWEB_SectionHeader" & Format(lvar, "00")
    If Not IsStyleExists(StyleName) Then
      
      Set vbStyle = vbDoc.Styles.Add(StyleName)
      vbStyle.basestyle = "Heading " & Format(lvar, "0")
On Error Resume Next
      vbStyle.NextParagraphStyle = vbDoc.Styles("Heading " & Format(lvar, "0")).NextParagraphStyle
On Error GoTo err_handler

''      vbStyle.Font.Name = "Arial"
      'vbStyle.Font.Color = wdColorWhite
'      vbStyle.Font.ColorIndex = wdWhite
''      vbStyle.Font.Bold = True
''      vbStyle.Font.Italic = False
''      vbStyle.Font.Size = 9
      'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
''      vbStyle.ParagraphFormat.SpaceBefore = 1
''      vbStyle.ParagraphFormat.SpaceAfter = 1
End If
   Next
   
'prgReport.Value = 2
ShowProgress 1, "Font Styles - Figure Headers"

   For lvar = 1 To 9
    StyleName = "RWEB_FigureHeader" & Format(lvar, "00")
    If Not IsStyleExists(StyleName) Then
   
      Set vbStyle = vbDoc.Styles.Add(StyleName)
On Error Resume Next
      vbStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
On Error GoTo err_handler
      vbStyle.Font.Name = "Arial"
      'vbStyle.Font.Color = wdColorWhite
'      vbStyle.Font.ColorIndex = wdWhite
      vbStyle.Font.Bold = True
      vbStyle.Font.Italic = False
      vbStyle.Font.Size = 9
      'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
      vbStyle.ParagraphFormat.SpaceBefore = 1
      vbStyle.ParagraphFormat.SpaceAfter = 1
    End If
   Next
   
'prgReport.Value = 3
ShowProgress 1, "Font Styles - Table Headers"
    StyleName = "RWEB_TableHeader"
    If Not IsStyleExists(StyleName) Then

   Set vbStyle = vbDoc.Styles.Add(StyleName)
On Error Resume Next
      vbStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
On Error GoTo err_handler
   vbStyle.Font.Name = "Arial"
   'vbStyle.Font.Color = wdColorWhite
'   vbStyle.Font.ColorIndex = wdWhite
   vbStyle.Font.Bold = True
   vbStyle.Font.Size = 9
   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
   vbStyle.ParagraphFormat.SpaceBefore = 1
   vbStyle.ParagraphFormat.SpaceAfter = 1
   End If
      
'prgReport.Value = 4
ShowProgress 1, "Font Styles - Data Headers"

    StyleName = "RWEB_DataHeader"
    If Not IsStyleExists(StyleName) Then

   Set vbStyle = vbDoc.Styles.Add(StyleName)
vbStyle.basestyle = "Normal"
On Error Resume Next
      vbStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
On Error GoTo err_handler
''   vbStyle.Font.Name = "Arial"
''   'vbStyle.Font.Color = wdColorWhite
   vbStyle.Font.Bold = True
   vbStyle.Font.Size = 9
   End If
''   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
''   vbStyle.ParagraphFormat.SpaceBefore = 1
''   vbStyle.ParagraphFormat.SpaceAfter = 1
      
'prgReport.Value = 5
ShowProgress 1, "Font Styles - Data Values"

    StyleName = "RWEB_DataValue"
    If Not IsStyleExists(StyleName) Then
   
   Set vbStyle = vbDoc.Styles.Add(StyleName)
vbStyle.basestyle = "Normal"
        On Error Resume Next
            vbStyle.NextParagraphStyle = vbDoc.Styles("Normal").NextParagraphStyle
        On Error GoTo err_handler
   
        ''   vbStyle.Font.Name = "Arial"
        ''   'vbStyle.Font.Color = wdColorWhite
        ''   vbStyle.Font.Bold = False
        vbStyle.Font.Size = 9
        ''   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
        ''   vbStyle.ParagraphFormat.SpaceBefore = 1
        ''   vbStyle.ParagraphFormat.SpaceAfter = 1
End If

'add table style
Dim BaseTableStyleName As String
For lvar = 1 To 9
    
    Dim StyleNameNoHeader As String
    StyleNameNoHeader = "RWEB_Table" & Format(lvar, "00") & "_NoHeader"
    If Not IsStyleExists(StyleNameNoHeader) Then
        Set vbStyleNoHeader = vbDoc.Styles.Add(StyleNameNoHeader, Type:=3)
        'vbStyleNoHeader.Table.Condition(0).Shading.BackgroundPatternColor = vbWhite
        'vbStyleNoHeader.Table.Condition(0).Shading.Texture = 0
    End If
    If lvar > 1 Then
        vbDoc.Styles(StyleNameNoHeader).basestyle = "RWEB_Table" & Format(lvar - 1, "00") & "_NoHeader"
    End If
    
    StyleName = "RWEB_Table" & Format(lvar, "00")
    If Not IsStyleExists(StyleName) Then
        ' 3 is table style
        Set vbStyle = vbDoc.Styles.Add(StyleName, Type:=3)
    End If
    vbDoc.Styles(StyleName).basestyle = StyleNameNoHeader
    
    StyleName = "RWEB_Body" & Format(lvar, "00")
    If Not IsStyleExists(StyleName) Then
        Set vbStyle = vbDoc.Styles.Add(StyleName)
    End If
Next
      
exit_sub:
   ReleaseObject vbStyle
   Exit Sub
   
err_handler:
   MsgBox Err.Description
   Resume exit_sub
End Sub
Private Function IsStyleExists(StyleName As String) As Boolean
Dim i As Integer
For i = 1 To UBound(strStyleList)
    If strStyleList(i) = StyleName Then
    IsStyleExists = True
    Exit Function
    End If
Next
End Function
Private Sub BuildStyleList()
Dim i As Integer
If UBound(strStyleList) = 0 Then
    ReDim strStyleList(vbDoc.Styles.Count) As String
    For i = 1 To vbDoc.Styles.Count
        'strStyleList(UBound(strStyleList)) = vbDoc.Styles(i)
        strStyleList(i) = vbDoc.Styles(i)
    Next
End If
End Sub


#If EarlyBind Then
   Public Sub InsertEndOfSection(oSection As Word.Section, sTxt As String)
#Else
   Public Sub InsertEndOfSection(oSection As Object, sTxt As String)
#End If
   'Set vbRange = vbSection.Range
   'vbRange.Start = vbRange.End
   
'Dim vbRange As Object
'Dim oRange As Word.Range
'
'   Set oRange = oSection.Range
'
'   oRange.Start = oSection.Range.Start
'   oRange.End = oSection.Range.End
'   oRange.Start = oRange.End
'   oRange.InsertParagraph
   
'GoTo exit_sub
   
   With oSection.Range
      .Start = .End
      '.InsertAfter vbCrLf
      .InsertParagraph
   End With

exit_sub:
   Exit Sub
End Sub


Public Sub NoDataAvailable(oSection As Object, ByVal sngSectionWidth As Single)
Dim vbTable As Object
Dim vbRange As Object

   On Error GoTo err_handler
   
   Set vbRange = oSection.Range
   vbRange.Start = vbRange.End

   Set vbTable = oSection.Range.Tables.Add(vbRange, 1, 1)
         
   'Size the columns
   vbTable.Cell(1, 1).Width = sngSectionWidth
   DataValueText "No Data available", vbTable.Cell(1, 1).Range
   vbTable.Cell(1, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphCenter
   Border vbRange

exit_sub:
   ReleaseObject vbRange
   ReleaseObject vbTable
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


#If EarlyBind Then
   Public Sub SectionHeader(SectionRange As Word.Range, Optional iLevel As Long = 1)
#Else
   Public Sub SectionHeader(SectionRange As Object, Optional iLevel As Long = 1)
#End If
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   With SectionRange
      .style = "RWEB_SectionHeader" & Format(iLevel, "00")
'      .Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = True
'      .Font.Size = 9
'      .Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub

#If EarlyBind Then
   Public Sub REXTemplate(NodeTemplateID As String, Optional iLevel As Long = 1)
#Else
   Public Sub REXTemplate(NodeTemplateID As String, Optional iLevel As Long = 1)
#End If
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Dim TemplateID As String
   Dim TemplateName As String
   TemplateName = ""
   
   TemplateID = Right(NodeTemplateID, Len(NodeTemplateID) - 4)
   
   Dim objTemplate As Object 'PDSIQry.Template
   Dim oREX As Object 'PDSIQry.QueryExport
   
   Dim objTemplateManager As PDSIQry.TemplateManagerInterface 'Object
  
   Dim strRWebConnection As String
   
   strRWebConnection = g_ConnectionString
   
   Dim UnitType As Long
   Select Case g_UnitStr
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
   End Select
   
'  oREX.Init strRWebConnection, strRWebConnection, g_UserID, UnitType, g_HoleID 'sProjectID 'WellID
   
   Set oREX = InstantiateREXObject(strRWebConnection, g_UserID, g_UnitStr, g_HoleID)
   
   Set objTemplateManager = oREX.GetTemplateManager
   
   On Error Resume Next
   Set objTemplate = objTemplateManager.GetTemplateByID(TemplateID)
   On Error GoTo err_handler
      
   If objTemplate Is Nothing Then
     GoTo exit_sub
   End If
   
   TemplateName = objTemplate.CustomName
   
   Dim vbSection, vbRange As Object
   
   Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   oREX.InsertREXTemplateIntoWord vbRange, objTemplate, g_HoleID

exit_sub:
   ReleaseObject oREX
   Me.MousePointer = vbDefault
   'Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
  If Err.number = -2147121104 Then
    MsgBox Err.number & " " & " Error processing REX template: " & TemplateName & ". Please recheck the REX template. Make sure REX template have valid results.", vbExclamation
  Else
    MsgBox (Err.number & " " & Err.Description & " " & Me.Name & ".AddREXTemplate")
  End If
  Resume exit_sub
 Resume


End Sub


#If EarlyBind Then
   Public Sub SectionHeaderText(sText As String, SectionRange As Word.Range, Optional iLevel As Long = 1)
   Dim vbStyle As Word.style
#Else
   Public Sub SectionHeaderText(sText As String, SectionRange As Object, Optional iLevel As Long = 1)
   Dim vbStyle As Object
#End If
   
         
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   With SectionRange
      '.Text = " "
      '.end = .start
      .style = "RWEB_SectionHeader" & Format(iLevel, "00")
'      .Font.Name = "Arial"
'      .Font.Color = wdColorWhite
'      .Font.Bold = True
'      .Font.Size = 9
'      .Shading.BackgroundPatternColorIndex = wdTeal
'      'On Error Resume Next
'      .ParagraphFormat.SpaceBefore = 1
'      .ParagraphFormat.SpaceAfter = 1
      .Text = sText
'      .Borders(wdBorderTop).Visible = True
'      .Borders(wdBorderBottom).Visible = True
'      .Borders(wdBorderLeft).Visible = True
'      .Borders(wdBorderRight).Visible = True

      'Set vbStyle = .Style
               
      '.ParagraphFormat.SpaceBefore = 1
      '.ParagraphFormat.SpaceAfter = 1
'      .Shading.BackgroundPatternColorIndex = wdTeal 'vbStyle.Shading.BackgroundPatternColorIndex
   End With
End Sub


#If EarlyBind Then
   Public Sub TableHeaderText(sText As String, oRange As Word.Range)
   Dim vbStyle As Word.style
#Else
   Public Sub TableHeaderText(sText As String, oRange As Object)
   Dim vbStyle As Object
#End If
   
   With oRange
      .style = "RWEB_TableHeader"
'      .Font.Name = "Arial"
'      .Font.Color = wdColorWhite
'      .Font.Bold = True
'      .Font.Size = 9
'      .Shading.BackgroundPatternColorIndex = wdTeal
'      'On Error Resume Next
'      .ParagraphFormat.SpaceBefore = 1
'      .ParagraphFormat.SpaceAfter = 1
      .Text = sText
'      .Borders(wdBorderTop).Visible = True
'      .Borders(wdBorderBottom).Visible = True
'      .Borders(wdBorderLeft).Visible = True
'      .Borders(wdBorderRight).Visible = True

      'Set vbStyle = .Style
               
      '.ParagraphFormat.SpaceBefore = 1
      '.ParagraphFormat.SpaceAfter = 1
'      .Shading.BackgroundPatternColorIndex = wdTeal ' vbStyle.Shading.BackgroundPatternColorIndex
   End With
End Sub
#If EarlyBind Then
Public Sub Well_Sketch(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
#Else
Public Sub Well_Sketch(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
#End If
   On Error GoTo err_handler
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
      
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
   Clipboard.Clear
   Clipboard.SetData oImagesBag.ReadProperty("WellSketchImage")
   vbRange.Paste
   vbRange.InsertCaption wdCaptionFigure, Title:=": Well Sketch", Position:=wdCaptionPositionBelow
   InsertEndOfSection vbSection, vbCrLf

err_handler:
   ReleaseObject vbSection
   ReleaseObject vbRange
End Sub

#If EarlyBind Then
Public Sub Well_TimeDepth(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
#Else
Public Sub Well_TimeDepth(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
#End If
   On Error GoTo err_handler
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
  
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
   Clipboard.Clear
   Clipboard.SetData oImagesBag.ReadProperty("TimeDepthImage")
   vbRange.Paste
   vbRange.InsertCaption wdCaptionFigure, Title:=": Time Vs Depth", Position:=wdCaptionPositionBelow
   InsertEndOfSection vbSection, vbCrLf
   
err_handler:
   ReleaseObject vbSection
   ReleaseObject vbRange
End Sub

#If EarlyBind Then
Public Sub WL_Horner(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
#Else
Public Sub WL_Horner(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
#End If

Dim rsSuite As ADODB.Recordset
Dim suiteNumber As Integer
   On Error GoTo err_handler
   Dim sSQL As String
   
   
   'get suite number
    If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite"
         sSQL = sSQL & " FROM Wireline_Header_Table"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(sWHAuto)
    Else
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite"
         sSQL = sSQL & " FROM Wireline_Header_Table"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto)
    End If
      
      RWEB_Open
      Set rsSuite = New ADODB.Recordset
      rsSuite.CursorLocation = adUseClient
      rsSuite.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      suiteNumber = rsSuite!Suite
      Set rsSuite.ActiveConnection = Nothing
      RWEB_Close
      Set rsSuite = Nothing
   
   
   
   
   If bInTitlePage Then
      If vbDoc.Sections.Count >= 1 Then
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count - 1)
      Else
         Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      End If
   Else
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
   End If
   
   Set vbRange = vbSection.Range
   If bInTitlePage Then
      If Mid$(vbRange, vbRange.End) = vbFormFeed Then
         vbRange.Start = vbRange.End - 1
      Else
         vbRange.Start = vbRange.End
      End If
   Else
      vbRange.Start = vbRange.End
   End If
   
       vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
       Clipboard.Clear
       Clipboard.SetData oImagesBag.ReadProperty("HornerSuite" & sWHAuto)
       vbRange.Paste
       vbRange.InsertCaption wdCaptionFigure, Title:=": Horner on Suite " & suiteNumber, Position:=wdCaptionPositionBelow
       InsertEndOfSection vbSection, vbCrLf
   
err_handler:
   ReleaseObject vbSection
   ReleaseObject vbRange
End Sub



#If EarlyBind Then
   Public Sub Border(oRange As Word.Range)
#Else
   Public Sub Border(oRange As Object)
#End If
   With oRange
      .Borders(wdBorderTop).Visible = True
      .Borders(wdBorderBottom).Visible = True
      .Borders(wdBorderLeft).Visible = True
      .Borders(wdBorderRight).Visible = True
      
   End With
End Sub


#If EarlyBind Then
   Public Sub DataHeader(SectionRange As Word.Range)
#Else
   Public Sub DataHeader(SectionRange As Object)
#End If
   With SectionRange
      .style = "RWEB_DataHeader"
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = True
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub


#If EarlyBind Then
   Public Sub DataHeaderText(sText As String, SectionRange As Word.Range)
#Else
   Public Sub DataHeaderText(sText As String, SectionRange As Object)
#End If
   With SectionRange
      .Text = " "
      .style = "RWEB_DataHeader"
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = True
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
      On Error Resume Next
      .Text = sText
'      .ParagraphFormat.SpaceBefore = 1
'      .ParagraphFormat.SpaceAfter = 1
   End With
End Sub


#If EarlyBind Then
   Public Sub DataValue(SectionRange As Word.Range)
#Else
   Public Sub DataValue(SectionRange As Object)
#End If
   With SectionRange
      .style = "RWEB_DataValue"
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = False
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub


#If EarlyBind Then
   Public Sub DataValueText(sText As String, SectionRange As Word.Range, Optional ByVal lSize As Long = 9)
#Else
   Public Sub DataValueText(sText As String, SectionRange As Object, Optional ByVal lSize As Long = 9)
#End If
   With SectionRange
      .style = "RWEB_DataValue"
      .Font.Size = lSize
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = False
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
      If Not IsNull(sText) Then
         On Error Resume Next
         .Text = sText
      Else
         .Text = ""
      End If
'      .ParagraphFormat.SpaceBefore = 1
'      .ParagraphFormat.SpaceAfter = 1
   End With
End Sub


Public Function GetElipsoid(ByVal EllipsoidID As String) As String
Dim sSQL As String
Dim sEllipsoid As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sEllipsoid = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSQL = "SELECT Ellipsoid " _
      & " FROM LU_Geodetic_Ellipsoid " _
      & " WHERE Ellipsoid_ID = " & SqlGUID(EllipsoidID)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("ELlipsoid").Value) Then
         sEllipsoid = rsTemp.Fields("ELlipsoid").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetElipsoid = sEllipsoid
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetEllipsoid" 'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Function GetDatum(ByVal DatumID As String) As String
Dim sSQL As String
Dim sDatum As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sDatum = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSQL = "SELECT Geodetic_Datum " _
      & " FROM LU_Geodetic_Datum " _
      & " WHERE Datum_ID = " & SqlGUID(DatumID)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Geodetic_Datum").Value) Then
         sDatum = rsTemp.Fields("Geodetic_Datum").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetDatum = sDatum
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Function GetElevation(ByVal ElevationID As String) As String
Dim sSQL As String
Dim sElevation As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sElevation = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSQL = "SELECT WEAuto,  ElevationType, Elevation_Code   " _
      & " FROM LU_Well_Elevations " _
      & " WHERE WEAuto = " & SqlGUID(ElevationID)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("ElevationType").Value) Then
         sElevation = rsTemp.Fields("ElevationType").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetElevation = sElevation
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetElevation"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Function GetWellName() As String
Dim sSQL As String
Dim rsTemp As ADODB.Recordset
Dim sWellName As String

   On Error GoTo err_handler
   
   sWellName = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSQL = "SELECT Well,WellType, Sidetrack " _
      & " FROM Well_Table,tblSidetrack " _
      & " WHERE tblSidetrack.HoleID = " & SqlGUID(g_HoleID) _
      & " AND tblSidetrack.WellID = Well_Table.Seq "
      '& " AND tblSidWell_Table.Seq = " & SqlGUID(g_WellID)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Well").Value) Then
         sWellName = rsTemp.Fields("Well").Value
      End If
   
      If Not IsNull(rsTemp.Fields("WellType").Value) Then
         If rsTemp.Fields("Sidetrack").Value <> 0 Then
            sWellName = sWellName & " " & rsTemp.Fields("WellType").Value
         Else
            If StrComp(rsTemp.Fields("WellType").Value, "MAIN", vbTextCompare) <> 0 Then
               sWellName = sWellName & " " & rsTemp.Fields("WellType").Value
            End If
         End If
      End If
   End If
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetWellName = sWellName
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetStatus"
   Resume exit_function
End Function


Public Function GetStatus(ByVal StatusID As String) As String
Dim sSQL As String
Dim sStatus As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sStatus = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   sSQL = "SELECT Class_Name " _
      & " FROM LU_Well_Classification " _
      & " WHERE WellClassID = " & SqlGUID(StatusID)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Class_Name").Value) Then
         sStatus = rsTemp.Fields("Class_Name").Value
      End If
   End If
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetStatus = sStatus
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetStatus"
   Resume exit_function
   
End Function


Public Function GetFormation(ByVal sFAutoID As String) As String
Dim sSQL As String
Dim sFormation As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sFormation = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   
   sSQL = "SELECT F.Formation_Name "
   sSQL = sSQL & " FROM Well_Formation_Tops_Table WFT, LU_Formations F "
   sSQL = sSQL & " WHERE WFT.FTAuto = " & SqlGUID(sFAutoID)
   sSQL = sSQL & " AND F.FormationID=WFT.FormationID"
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Formation_Name").Value) Then
         sFormation = rsTemp.Fields("Formation_Name").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetFormation = sFormation
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Function GetContractor(ByVal sContractorTypeLinkID As String) As String
Dim sSQL As String
Dim sContractor As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sContractor = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   
   sSQL = "SELECT MC.ContractorName "
   sSQL = sSQL & " FROM LU_ContractorTypeLink CTL, LU_MasterContractors MC "
   sSQL = sSQL & " WHERE CTL.ContractorTypeLinkID = " & SqlGUID(sContractorTypeLinkID)
   sSQL = sSQL & " AND CTL.ContractorID=MC.ContractorID"
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("ContractorName").Value) Then
         sContractor = rsTemp.Fields("ContractorName").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetContractor = sContractor
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Function GetGasType(ByVal sGasType As String) As String
Dim sSQL As String
Dim sGasDescription As String
Dim rsTemp As ADODB.Recordset
   
   On Error GoTo err_handler
   
   sGasDescription = ""
   
   RWEB_Open
   
   Set rsTemp = New ADODB.Recordset
   
   sSQL = "SELECT Gas_Description "
   sSQL = sSQL & " FROM Gas_Types "
   sSQL = sSQL & " WHERE Gas_Type = " & SqlChar(sGasType)
   rsTemp.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   
   If Not rsTemp.EOF Then
      If Not IsNull(rsTemp.Fields("Gas_Description").Value) Then
         sGasDescription = rsTemp.Fields("Gas_Description").Value
      End If
   End If
   
   
exit_function:
   ReleaseObject rsTemp
   
   RWEB_Close
   GetGasType = sGasDescription
   Exit Function

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Public Sub GetWSAutoData(ByVal sWPDAutoID As String)
Dim sSQL As String
Dim oRS As ADODB.Recordset
   
   On Error GoTo err_handler
   
   ReleaseObject colWSAuto
   Set colWSAuto = New Collection
   
   sSQL = ""
   sSQL = sSQL & " SELECT WSAuto" 'Pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS,SampleNumber "
   sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD, Wireline_Run_Table R, Wireline_Sample_Table WST "
   sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
   sSQL = sSQL & " AND WPD.WRAuto = R.WRAuto "
   sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
   
   sSQL = sSQL & " ORDER BY WPD.Pretest_Number,SampleNumber"

   RWEB_Open
   Set oRS = New ADODB.Recordset
   oRS.CursorLocation = adUseClient
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close

   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         colWSAuto.Add oRS.Fields("WSAuto").Value
         oRS.MoveNext
      Loop
   End If

exit_sub:
   ReleaseObject oRS
   
   RWEB_Close
   Exit Sub

err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".GetWSAutoData"  'Me.Name & ".GetEllipsoid"
   Resume exit_sub
   
End Sub


Private Sub cmdCancel_Click()
   If MsgBox("Do you really want to cancel this process?", vbQuestion + vbYesNoCancel) = vbYes Then
      bUserPressedCancel = True
   End If

End Sub

Private Sub Form_Activate()
Static bBeenHere As Boolean

   If bBeenHere Then Exit Sub
   
   bBeenHere = True
   
   GenerateReport

   Unload Me
End Sub

Private Sub Form_Load()
   lblProcess.BorderStyle = 0
   lblProcessDetail.BorderStyle = 0
   lblProcessDetail.Caption = ""
   bUserPressedCancel = False
End Sub


Private Function GetPath(st As String) As String
    Dim pos1 As Long, pos2 As Long, pos3 As Long
    Dim stPath As String

    pos1 = InStr(st, "Path")
    If pos1 > 0 Then
        pos2 = InStr(pos1, st, vbNullChar)
        stPath = Mid$(st, pos1, pos2 - pos1)
        pos3 = InStr(stPath, "=")
        If pos3 > 0 Then
            stPath = Mid$(stPath, pos3 + 1)
            GetPath = stPath
        End If
    End If
End Function


#If EarlyBind Then
   Public Sub CustomObject(objKey As String, vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub CustomObject(objKey As String, vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
'Dim rs As ADODB.Recordset
'Dim rsHeader As ADODB.Recordset
'Dim rsDetail As ADODB.Recordset
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
Dim lColData As Long
Dim lActualCol As Long
Dim nActualColumns As Long
Dim sText As String
Dim iPos As Long
Dim sBuff As String
Dim sTextToPlace As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   'Retrieve my Report Object
   Set oRptObject = stdFuncs.CReportObjects(objKey)

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
 
  
   RWEB_Open
   
   sRigRTAboveDatum = 0

      
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      If oRptObject.ShowHeading Then
         CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
         
      'lRowData = lRow + 1
      
'      Set vbRange = vbTable.Range
'      vbRange.Start = vbRange.End
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 8, 4)

'      Set oLayer = oRptObject.CLayers(1)
'      vbTable.Rows(2).Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
'      vbTable.Rows(2).Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
'      vbTable.Rows(2).Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
'      vbTable.Rows(2).Cells(4).Width = sngSectionWidth - vbTable.Rows(2).Cells(1).Width - vbTable.Rows(2).Cells(2).Width - vbTable.Rows(2).Cells(3).Width
      
      ReleaseObject vbTable
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      lRowData = 1
      
      'Build the framework
      For Each oLayer In oRptObject.CLayers
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         If oLayer.CComponents.Count > 0 Then
            
            'Determine Actual columns
            nActualColumns = 0
            For Each oComp In oLayer.CComponents
               If oComp.WidthPct = 0 Then
                  oComp.KeepWithPrevious = True
               End If
               
               'determine actual column to place data
               If (Not oComp.KeepWithPrevious) Or (lColData = 1) Then
                  nActualColumns = nActualColumns + 1
               End If
            Next
            
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, nActualColumns) 'oLayer.CComponents.Count)
            lRow = lRow + 1
            
            lCol = 0
            sngRowWidth = 0
            For Each oComp In oLayer.CComponents
               If (Not oComp.KeepWithPrevious) Or (lColData = 1) Then
                  lCol = lCol + 1
                  'If lCol <> oLayer.CComponents.Count Then
                     vbTable.Cell(lRow, lCol).Width = sngSectionWidth * (oComp.WidthPct / 100)
                     sngRowWidth = sngRowWidth + vbTable.Cell(lRow, lCol).Width
                  'Else
                  '   vbTable.cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
                  'End If
               End If
            Next
            
            'Adjust last column size?
            vbTable.Cell(lRow, lCol).Width = vbTable.Cell(lRow, lCol).Width + (sngSectionWidth - sngRowWidth)
         End If
      Next
      
     
      'Border the data
      If oRptObject.CLayers.Count = 0 Then
         GoTo exit_sub
      End If
      
      On Error GoTo exit_sub  'If error - probably nothing defined in the report object
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      On Error GoTo err_handler
      
      'Plug in the data
      lLayer = 0
      For Each oLayer In oRptObject.CLayers
         lColData = 1
         lActualCol = 0
         lLayer = lLayer + 1
         For Each oComp In oLayer.CComponents
            
            'determine actual column to place data
            If (Not oComp.KeepWithPrevious) Or (lColData = 1) Then
               lActualCol = lActualCol + 1
            End If
           
            If oComp.ComponentName = "{WellName}" Then
               sSQL = "SELECT Well FROM Well_Table WHERE Seq=" & SqlGUID(g_WellID)
               Set rs = GetDataSet(sSQL)
               DataHeaderText rs.Fields(0).Value, vbTable.Cell(lRowData, lActualCol).Range
            ElseIf Left$(oComp.ComponentName, 6) = "{text}" Then
               sTextToPlace = Mid$(oComp.ComponentName, 7)
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
               
            ElseIf oComp.ComponentName = "{RigName}" Then
               sSQL = "SELECT Rig_Name FROM Well_Table WHERE Seq=" & SqlGUID(g_WellID)
               Set rs = GetDataSet(sSQL)
               sTextToPlace = rs.Fields(0).Value
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
            
            ElseIf oComp.ComponentName = "{DGRDate}" Then
               sSQL = "SELECT Report_Date FROM Morning_Report_Table "
               sSQL = sSQL & " WHERE HoleID=" & SqlGUID(g_HoleID)
               ''sSQL = sSQL & " WHERE MRAuto=" & SqlGUID(DGR_ID)
               Set rs = GetDataSet(sSQL)
               sTextToPlace = Format$(rs.Fields(0).Value, "Mmmm Dd, yyyy, ")
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
            ElseIf oComp.ComponentName = "{DGRPeriod}" Then
               sSQL = "SELECT ReportPeriod FROM tblAdmin "
               Set rs = GetDataSet(sSQL)
               sTextToPlace = "06:00"
               If Not IsNull(rs.Fields(0).Value) Then
                  If rs.Fields(0).Value <> 0 Then
                     sTextToPlace = "00:00"
                  End If
               End If
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
           
            ElseIf oComp.ComponentName = "{RigRT}" Then
               sSQL = "SELECT Rig_RT_above_Datum FROM Well_Table WHERE Seq=" & SqlGUID(g_WellID)
               Set rs = GetDataSet(sSQL)
               sTextToPlace = Format$(cu.getX("Well_Table", "Rig_RT_above_Datum", rs.Fields(0).Value), "0.00")
               sTextToPlace = sTextToPlace & cu.Label("Well_Table", "Rig_RT_above_Datum")
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
               
            ElseIf oComp.ComponentName = "{WaterDepth}" Then
               sSQL = "SELECT Water_Depth FROM Well_Table WHERE Seq=" & SqlGUID(g_WellID)
               Set rs = GetDataSet(sSQL)
               sTextToPlace = Format$(cu.getX("Well_Table", "Water_Depth", rs.Fields(0).Value), "0.00")
               sTextToPlace = sTextToPlace & cu.Label("Well_Table", "Water_Depth")
               If oComp.KeepWithPrevious Then
                  sText = AppendToPreviousField(vbTable.Cell(lRowData, lActualCol).Range.Text, sTextToPlace)
                  vbTable.Cell(lRowData, lActualCol).Range.Text = sText
               Else
                  DataHeaderText sTextToPlace, vbTable.Cell(lRowData, lActualCol).Range
               End If
            End If   'If lColData = nnn
            
            lColData = lColData + 1
         Next
         
         If oLayer.CComponents.Count > 0 Then
            lRowData = lRowData + 1
         End If
      Next
      


exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   'ReleaseObject rs
   ReleaseObject cu
   ReleaseObject rs
   ReleaseObject oLayer
   ReleaseObject oComp
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


Public Function GetDataSet(ByVal sSQL As String) As ADODB.Recordset
Dim rs As ADODB.Recordset

   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   Set GetDataSet = rs
End Function


Public Function AppendToPreviousField(ByVal sBuf As String, ByVal sAppendText As String) As String
Dim iPos As Long

   'find the end of text (find last printable character)
   iPos = Len(sBuf)
   Do While (iPos > 0)
      If (Asc(Mid$(sBuf, iPos)) < 32) Then
         iPos = iPos - 1
      Else
         Exit Do
      End If
   Loop
   
   If iPos > 0 Then
      sBuf = Mid$(sBuf, 1, iPos) + sAppendText '+ Mid$(sBuf, iPos + 1)
   Else
      sBuf = sAppendText
   End If
   
   AppendToPreviousField = sBuf
End Function

