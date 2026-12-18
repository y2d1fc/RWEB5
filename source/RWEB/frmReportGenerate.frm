VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmReportGenerate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Generating Report"
   ClientHeight    =   2385
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   ControlBox      =   0   'False
   Icon            =   "frmReportGenerate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar prgReport 
      Height          =   345
      Left            =   720
      TabIndex        =   0
      Top             =   1410
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   609
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label lblProcess 
      Height          =   735
      Left            =   660
      TabIndex        =   1
      Top             =   540
      Width           =   4575
   End
End
Attribute VB_Name = "frmReportGenerate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sReportName As String
Public sPreparedBy As String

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


Dim vbWord As Word.Application 'Object
Dim vbdoc As Word.Document
Dim vbTOC As Word.TableOfContents
Dim vbTOF As Word.TableOfFigures


Private Sub ShowProgress(ByVal lStep As Long, ByVal sProcess As String)
   prgReport.Value = lStep
   lblProcess.Caption = sProcess
   DoEvents
End Sub


Public Sub GenerateReport()
Dim vbBookmark As Word.Bookmark
Dim vbSection As Word.Section
Dim vbRange As Word.Range
Dim vbField As Word.field
Dim vbTable As Word.Table
Dim vbFrame As Word.Frame
Dim vbParagraph As Word.Paragraph

Dim vbStyle As Word.Style

Dim oNode As MSComctlLib.Node
Dim iLevel As Long
Dim colNodes As Collection

   Screen.MousePointer = vbHourglass
   
   'prgReport.Value = 0
   ShowProgress 0, "Generating Report"
   prgReport.Max = frmReport.tvwReport.Nodes.Count + 7
   prgReport.min = 0
   
   Set colNodes = New Collection

'   Set cu = New Geol_UOM.UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load
   
   Set vbWord = New Word.Application 'CreateObject("Word.Application")
   
   Set vbTOC = Nothing
   
   'Set vbWord = GetObject("", "Word.Application")
   
   With vbWord
      
      '.Visible = True
      
      Set vbdoc = .Documents.Add
      
      SetUpDocumentStyles

      HeadingsAndFooters
      
      
      Set oNode = frmReport.tvwReport.Nodes("DOCROOT")
      
      
      
      
      Do While (Not oNode Is Nothing)
'         prgReport.Value = oNode.Index
         
         'Debug.Print oNode.Text
         
         If Not (oNode.Child Is Nothing) Then
            colNodes.Add oNode.Key
            Set oNode = oNode.Child
         ElseIf Not (oNode.Next Is Nothing) Then
            Set oNode = oNode.Next
         Else
            Do While colNodes.Count > 0
               'If colNodes.Count > 0 Then
                  Set oNode = frmReport.tvwReport.Nodes(colNodes(colNodes.Count))
                  colNodes.Remove colNodes.Count
                  If Not (oNode.Next Is Nothing) Then
                     Set oNode = oNode.Next
                     Exit Do
                  Else
                     Set oNode = Nothing
                  End If
               'Else
               '   Set oNode = Nothing
               'End If
            Loop
         End If
         
         iLevel = colNodes.Count
         
         If Not (oNode Is Nothing) Then
            Select Case oNode.Key
               Case "Title":                             TitlePage
               Case "Table_Of_Contents":                 TableOfContents iLevel
               Case "Table_Of_Figures":                  TableOfFigures iLevel
               Case "Location_Details":                  LocationDetails vbdoc, iLevel
               Case "Participating_Interests":           ParticipatingInterests vbdoc, iLevel
               Case "Primary_Dates":                     PrimaryDates vbdoc, iLevel
               Case "Well_Section_Dates":                WellSectionDates vbdoc, iLevel
               Case "Well_Status":                       WellStatus vbdoc, iLevel
               Case "Casing_Summary":                    CasingSummary vbdoc, iLevel
               Case "Hole_Summary":                      HoleSummary vbdoc, iLevel
               Case "Well_Completion_Details":           WellCompletionDetails vbdoc, iLevel
               Case "Formation_Tops":                    FormationTops vbdoc, iLevel
               Case "Wireline_Logging_Temperature_Summary": WirelineLogging_TemperatureSummary vbdoc, iLevel
               Case "Wireline_Pressure_Summary":         WirelinePressureSummary vbdoc, iLevel
               Case "Sidewall_Core_Shot_Summary":        SidewallCoreShotSummary vbdoc, iLevel
               Case "Sidewall_Core_Recovery_Tabular_Summary": SidewallCoreRecoveryTabularSummary vbdoc, iLevel
               Case "Rotary_Coring_Summary":             RotaryCoringSummary vbdoc, iLevel
               Case "Rotary_Core_Recovery_Tabular_Summary": RotaryCoreRecoveryTabularSummary vbdoc, iLevel
               Case "LWD_Summary":                       LWDSummary vbdoc, iLevel
               Case "Coring_Summary":                    CoringSummary vbdoc, iLevel
               Case "Geological_Summary":                GeologicalSummary vbdoc, iLevel
               Case "Drilling_Summary":                  DrillingSummary vbdoc, iLevel
               
               Case Else
                  If oNode.Key = "DOCROOT" Then
                  
                  ElseIf Left$(oNode.Key, 8) = "SECTHDR-" Then
                     CreateHeading oNode.Text, iLevel
                  
                  ElseIf Left$(oNode.Key, 7) = "DOCHDR-" Then
                     CreateHeading oNode.Text, iLevel
                     InsertDocument "D:\BFR2003.pdf"
                  ElseIf Left$(oNode.Key, 7) = "FIGHDR-" Then
                     CreateHeading oNode.Text, iLevel
                     InsertFigure "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEBPic.bmp", "RWEB Logo"
                  Else
                     MsgBox oNode.Key
                  End If
            End Select
            
            If oNode.Key <> "Title" And oNode.Key <> "Table_Of_Contents" Then
               Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
               InsertEndOfSection vbSection, vbCrLf
            End If
         
            If Not (vbTOC Is Nothing) Then
               vbTOC.Update
            End If
         
            'prgReport.Value = oNode.Index + 7
            ShowProgress oNode.Index + 7, oNode.Text
            DoEvents
         
         End If
      
      Loop
      
      'Set oNode = oNode.Next
      
      'For Each oNode In tvwReport.Nodes
      
      'Next
      
      
   
      If Not (vbTOF Is Nothing) Then
         vbTOF.Update
      End If
      
      If Not (vbTOC Is Nothing) Then
         vbTOC.Update
      End If
      
      .Visible = True
   End With

   ReleaseObject vbWord
   
   Screen.MousePointer = vbDefault
   
   Exit Sub

      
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


Private Sub TableOfContents(Optional ByVal iLevel As Long = 1)
Dim vbRange As Word.Range
Dim vbSection As Word.Section
Dim vbParagraph As Word.Paragraph

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'vbRange.InsertCrossReference WdReferenceType, WdReferenceKind
   
   CreateHeading "CONTENTS", iLevel
   
   'vbRange.Text = "CONTENTS" & vbCrLf & vbCrLf
   'vbRange.Style = "RWEB_SectionHeader"
   'vbRange.Paragraphs(1).Style = "RWEB_SectionHeader01"
   'vbRange.Paragraphs(1).Alignment = wdAlignParagraphCenter
   
   InsertEndOfSection vbSection, vbCrLf
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTOC = vbdoc.TablesOfContents.Add(vbRange)
   'vbdoc.TablesOfContents (1)
   'Set vbTOC = vbdoc.TablesOfContents(1)
   
   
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
   
   vbTOC.Update
   
   'Next Section
   '=============
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   vbRange.InsertBreak wdSectionBreakNextPage

End Sub


Private Sub TableOfFigures(Optional ByVal iLevel As Long = 1)
Dim vbRange As Word.Range
Dim vbSection As Word.Section
Dim vbParagraph As Word.Paragraph

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   'vbRange.InsertCrossReference WdReferenceType, WdReferenceKind
   
   CreateHeading "FIGURES", iLevel
   
   'vbRange.Text = "CONTENTS" & vbCrLf & vbCrLf
   'vbRange.Style = "RWEB_SectionHeader"
   'vbRange.Paragraphs(1).Style = "RWEB_SectionHeader01"
   'vbRange.Paragraphs(1).Alignment = wdAlignParagraphCenter
   
   InsertEndOfSection vbSection, vbCrLf
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTOF = vbdoc.TablesOfFigures.Add(vbRange)
   'vbdoc.TablesOfContents (1)
   'Set vbTOC = vbdoc.TablesOfContents(1)
   
   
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
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   vbRange.InsertBreak wdSectionBreakNextPage

End Sub


Private Sub TitlePage()
Dim vbSection As Word.Section
Dim vbRange As Word.Range
Dim vbParagraph As Word.Paragraph

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   'Create a new Section following
   'Next Section
   '=============
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   vbRange.InsertBreak wdSectionBreakNextPage
   'Set vbSection = vbDoc.Sections.Add
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count - 1)
   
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
   
   
   'Contractor Operator
   Set vbRange = vbSection.Range
   'vbRange.Start = vbRange.End
   'Set vbParagraph = vbRange.Paragraphs.Add '(vbRange)
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   
   Set vbRange = vbParagraph.Range
   'vbRange.Start = vbRange.End
   
   vbRange.Text = "Contractor Operator" & vbCrLf & vbCrLf & vbCrLf
   vbRange.Font.Bold = True
   vbRange.Font.Size = 18
   vbRange.Font.Name = "Arial (Western)"
   'vbParagraph.Alignment = wdAlignParagraphCenter
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   'Document Title
   'Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   
   Set vbRange = vbParagraph.Range
   'vbRange.Start = vbRange.End
   
   If sReportName <> "" Then
      sReportName = "Report Name"
   End If
   
   vbRange.Text = sReportName & vbCrLf & vbCrLf & vbCrLf
   vbRange.Font.Bold = True
   vbRange.Font.Size = 16
   vbRange.Font.Name = "Arial (Western)"
   'vbParagraph.Alignment = wdAlignParagraphCenter
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   'Well Name
   'Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   
   Set vbRange = vbParagraph.Range
   'vbRange.Start = vbRange.End
   
   vbRange.Text = sWellName & vbCrLf & vbCrLf & vbCrLf
   vbRange.Font.Bold = True
   vbRange.Font.Size = 18
   vbRange.Font.Name = "Arial (Western)"
   'vbParagraph.Alignment = wdAlignParagraphCenter
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   '      vbRange.InsertAfter "WELL CARD" & vbCrLf & vbCrLf & vbCrLf
   '     vbRange.InsertAfter sWellName & vbCrLf & vbCrLf & vbCrLf
   
   'Date
   'Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
   
   Set vbRange = vbParagraph.Range
   'vbRange.Start = vbRange.End
   
   vbRange.Text = "DATE: " & vbTab
   vbRange.Font.Bold = True
   vbRange.Font.Size = 9
   
   vbRange.Start = vbRange.End
   vbRange.Text = Format(Now(), "dd-Mmm-yyyy") & vbCrLf
   vbRange.Font.Bold = False
   vbRange.Font.Size = 10
   
   'vbParagraph.Alignment = wdAlignParagraphRight
   vbRange.ParagraphFormat.Alignment = wdAlignParagraphRight
   'vbRange.Font.Name = "Arial (Western)"
   
   'Prepared By
   If Trim$(sPreparedBy) <> "" Then
      'Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      Set vbParagraph = vbSection.Range.Paragraphs.Add(vbRange)
      
      Set vbRange = vbParagraph.Range
      'vbRange.Start = vbRange.End
      
      vbRange.Text = "PREPARED BY:" & vbTab
      vbRange.Font.Bold = True
      vbRange.Font.Size = 9
      'vbRange.Font.Name = "Arial (Western)"
      
      vbRange.Start = vbRange.End
      vbRange.Text = sPreparedBy
      vbRange.Font.Bold = False
      vbRange.Font.Size = 10
      
      'vbParagraph.Alignment = wdAlignParagraphRight
      vbRange.ParagraphFormat.Alignment = wdAlignParagraphRight
   End If
   
   '      Set vbRange = vbSection.Range
   '      vbRange.Start = vbRange.End
   '      vbRange.InsertAfter "DATE: " & Format(Now(), "dd-Mmm-yyyy") & vbCrLf
   '      vbRange.InsertAfter "PREPARED BY:"
   
      
End Sub


Private Sub HeadingsAndFooters()
Dim vbSection As Word.Section
Dim vbRange As Word.Range
'Dim vbParagraph As Word.Paragraph
Dim vbFrame As Word.Frame
Dim vbField As Word.field

   'Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   vbSection.PageSetup.LeftMargin = vbWord.CentimetersToPoints(1.5)
   vbSection.PageSetup.RightMargin = vbWord.CentimetersToPoints(1.5)
   vbSection.PageSetup.Orientation = wdOrientPortrait
   
   vbSection.Borders(wdBorderTop).Visible = False
   vbSection.Borders(wdBorderBottom).Visible = False
   vbSection.Borders(wdBorderLeft).Visible = False
   vbSection.Borders(wdBorderRight).Visible = False
         
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   'vbSection.Headers(wdHeaderFooterFirstPage).PageNumbers
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   vbSection.Range.Paragraphs.Alignment = wdAlignParagraphLeft
   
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
   Set vbFrame = vbRange.Frames.Add(vbRange)
   Set vbRange = vbFrame.Range
   vbRange.Text = sWellName
   vbRange.Font.Name = "Arial"
   vbRange.Font.Size = 9
   vbRange.Font.Bold = True
   vbRange.Font.Italic = True
   
   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
   vbFrame.Width = vbWord.CentimetersToPoints(8)
   vbFrame.HeightRule = wdFrameAuto
   
   vbFrame.Borders(wdBorderTop).Visible = False
   vbFrame.Borders(wdBorderBottom).Visible = False
   vbFrame.Borders(wdBorderLeft).Visible = False
   vbFrame.Borders(wdBorderRight).Visible = False
   
   'Report Name
   Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
   Set vbFrame = vbRange.Frames.Add(vbRange)
   Set vbRange = vbFrame.Range
   vbRange.Text = sReportName
   vbRange.Font.Name = "Times New Roman"
   vbRange.Font.Size = 9
   vbRange.Font.Bold = False
   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight
   
   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
   vbFrame.Width = vbWord.CentimetersToPoints(6)
   vbFrame.HeightRule = wdFrameAuto
   
   vbFrame.Borders(wdBorderTop).Visible = False
   vbFrame.Borders(wdBorderBottom).Visible = False
   vbFrame.Borders(wdBorderLeft).Visible = False
   vbFrame.Borders(wdBorderRight).Visible = False
   
   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
   vbFrame.HorizontalPosition = wdFrameRight
   
   'Page Numbering
   Set vbRange = vbSection.Headers(wdHeaderFooterPrimary).Range
   vbRange.Start = vbRange.End
   Set vbFrame = vbRange.Frames.Add(vbRange)
   
   Set vbRange = vbFrame.Range
   vbRange.Text = "Page "
   
   Set vbRange = vbFrame.Range
   vbRange.Start = vbRange.End
   Set vbField = vbFrame.Range.Fields.Add(vbRange, wdFieldPage)
   
   Set vbRange = vbFrame.Range
   vbRange.Start = vbRange.End
   vbRange.Text = " of "
   
   Set vbRange = vbFrame.Range
   vbRange.Start = vbRange.End
   Set vbField = vbFrame.Range.Fields.Add(vbRange, wdFieldNumPages)
   
   Set vbRange = vbFrame.Range
   vbRange.Font.Name = "Times New Roman"
   vbRange.Font.Size = 10
   vbRange.Font.Bold = True
   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight
   
   vbFrame.WidthRule = wdFrameExact 'wdFrameExact'wdFrameAuto
   vbFrame.Width = vbWord.CentimetersToPoints(6)
   vbFrame.HeightRule = wdFrameAuto
   'vbFrame.HeightRule = wdFrameExact
   'vbFrame.Height = 1
   
   vbFrame.Borders(wdBorderTop).Visible = False
   vbFrame.Borders(wdBorderBottom).Visible = False
   vbFrame.Borders(wdBorderLeft).Visible = False
   vbFrame.Borders(wdBorderRight).Visible = False
   
   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
   vbFrame.HorizontalPosition = wdFrameRight
   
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
   
'prgReport.Value = 6
ShowProgress 6, "Page Headers"
   
   'Set up Page Footer
   '-------------------
   
   vbSection.Footers(wdHeaderFooterPrimary).Range.Borders(wdBorderTop).Visible = True
   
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
   vbRange.Font.Name = "Arial (Western)"
   vbRange.Font.Size = 6
   vbRange.Font.Bold = True
   
   vbRange.Start = vbRange.End
   vbRange.Text = Chr$(227)
   vbRange.Font.Name = "Symbol"
   vbRange.Font.Size = 8
   vbRange.Font.Bold = False
   
   vbRange.Start = vbRange.End
   vbRange.Text = "Petroleum Data Systems Intl. Pty Ltd. 2002-2003 " & vbCrLf & "All rights Reserved."
   vbRange.Font.Name = "Arial (Western)"
   vbRange.Font.Size = 6
   vbRange.Font.Bold = True
   
   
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
   Set vbFrame = vbRange.Frames.Add(vbRange)
   
   vbFrame.WidthRule = wdFrameExact 'wdFrameAuto
   vbFrame.Width = vbWord.CentimetersToPoints(6)
   vbFrame.HeightRule = wdFrameAuto
   
   vbFrame.Borders(wdBorderTop).Visible = False
   vbFrame.Borders(wdBorderBottom).Visible = False
   vbFrame.Borders(wdBorderLeft).Visible = False
   vbFrame.Borders(wdBorderRight).Visible = False
   
   vbFrame.RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
   vbFrame.HorizontalPosition = wdFrameRight
   
   Set vbRange = vbFrame.Range
   'Set vbRange = vbSection.Footers(wdHeaderFooterPrimary).Range.Frames(1).Range
   vbRange.Text = "Report Printed on: " & Format(Date, "dd-Mmm-yyyy") & " at " & Format(Now, "hh:mm")
   vbRange.Font.Name = "Arial"
   vbRange.Font.Size = 8
   vbRange.Font.Bold = False
   
   vbRange.Paragraphs(1).Alignment = wdAlignParagraphRight

'prgReport.Value = 7
ShowProgress 7, "Page Footers"

End Sub


Public Sub LocationDetails(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
'Dim rs As ADODB.Recordset
'Dim rsHeader As ADODB.Recordset
'Dim rsDetail As ADODB.Recordset
Dim vbSection As Word.Section
Dim vbRange As Word.Range
Dim vbTable As Word.Table
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As Geol_UOM.UOM
Dim sRigRTAboveDatum As Single

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

   sRigRTAboveDatum = 0

      If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = "SELECT Well,Contract_Operator,Location,Permit,Class_Name AS Status,Rig_Name,Water_Depth,Rig_RT_Above_Datum, "
         sSQL = sSQL & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, "
         sSQL = sSQL & " UTM_Zone, Ellipsoid_ID, Cost_Code, "
         sSQL = sSQL & " DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, "
         sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary "

         sSQL = sSQL & " FROM  Well_Table, LU_Well_Classification "
         sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
         sSQL = sSQL & " AND Well_Table.StatusID = LU_Well_Classification.WellClassID (+) "
      Else
         sSQL = "SELECT Well,Contract_Operator,Location,Permit,Class_Name AS 'Status',Rig_Name,Water_Depth,Rig_RT_Above_Datum," _
            & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, " _
            & " UTM_Zone, Ellipsoid_ID, Cost_Code, "
         sSQL = sSQL & " DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, "
         sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary "
         sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
            & " WHERE Seq = " & SqlGUID(WellID)
      End If
      
      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close


      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_LOCATION_DETAILS, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 8, 4)
      
      'Border the data
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      
      DataHeaderText "Latitude:", vbTable.Cell(2, 1).Range
      DataHeaderText "Longitude:", vbTable.Cell(3, 1).Range
      DataHeaderText "UTM Easting (m):", vbTable.Cell(4, 1).Range
      DataHeaderText "UTM Northing (m):", vbTable.Cell(5, 1).Range
      DataHeaderText "UTM Zone:", vbTable.Cell(6, 1).Range
      DataHeaderText "Geodetic Datum:", vbTable.Cell(7, 1).Range
      DataHeaderText "Geodetic Ellipsoid:", vbTable.Cell(8, 1).Range
      DataHeaderText "Permit:", vbTable.Cell(9, 1).Range
      
      DataHeaderText "Seismic Reference:", vbTable.Cell(2, 3).Range
      DataHeaderText "Rig:", vbTable.Cell(3, 3).Range
      DataHeaderText "Permanent Datum:", vbTable.Cell(4, 3).Range
      DataHeaderText "Rig RT to Datum:", vbTable.Cell(5, 3).Range
      DataHeaderText "GL Elevation:", vbTable.Cell(6, 3).Range
      DataHeaderText "Water Depth:", vbTable.Cell(7, 3).Range
      DataHeaderText "", vbTable.Cell(8, 3).Range
      DataHeaderText "", vbTable.Cell(9, 3).Range
      
      If Not IsNull(rsWell.Fields("Lat_Deg").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Lat_Deg").Value), "000") & Chr$(176)
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Min").Value, "00") & "'"
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Sec").Value, "00.000") & Chr$(34)
         If rsWell.Fields("Lat_Deg").Value < 0 Then
            sTxt = sTxt & " South"
         Else
            sTxt = sTxt & " North"
         End If

         DataValueText sTxt, vbTable.Cell(2, 2).Range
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
         DataValueText sTxt, vbTable.Cell(3, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Easting").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Easting").Value), "###,##0.000")
         If rsWell.Fields("Easting").Value < 0 Then
            sTxt = sTxt & " W"
         Else
            sTxt = sTxt & " E"
         End If
         DataValueText sTxt, vbTable.Cell(4, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Northing").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Northing").Value), "###,##0.000")
         If rsWell.Fields("Northing").Value < 0 Then
            sTxt = sTxt & " S"
         Else
            sTxt = sTxt & " N"
         End If
         DataValueText sTxt, vbTable.Cell(5, 2).Range
      End If
      If Not IsNull(rsWell.Fields("UTM_Zone").Value) Then
         DataValueText Format(rsWell.Fields("UTM_Zone").Value, "0"), vbTable.Cell(6, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Datum_ID").Value) Then
         DataValueText GetDatum(rsWell.Fields("Datum_ID").Value), vbTable.Cell(7, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Ellipsoid_ID").Value) Then
         DataValueText GetElipsoid(rsWell.Fields("Ellipsoid_ID").Value), vbTable.Cell(8, 2).Range
      End If
      If Not IsNull(rsWell.Fields("Licence_Number").Value) Then
         DataValueText rsWell.Fields("Licence_Number").Value, vbTable.Cell(9, 2).Range
      End If
      
      If Not IsNull(rsWell.Fields("Seismic_Reference").Value) Then
         DataValueText rsWell.Fields("Seismic_Reference"), vbTable.Cell(2, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Rig_Name").Value) Then
         DataValueText rsWell.Fields("Rig_Name").Value, vbTable.Cell(3, 4).Range
      End If
      If Not IsNull(rsWell.Fields("WEAuto").Value) Then
         DataValueText GetElevation(rsWell.Fields("WEAuto").Value), vbTable.Cell(4, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Rig_RT_above_Datum").Value) Then
         sRigRTAboveDatum = cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell.Fields("Rig_RT_above_Datum").Value)
         sTxt = Format(sRigRTAboveDatum, "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Rig_RT_above_Datum") & ")"
         DataValueText sTxt, vbTable.Cell(5, 4).Range
      End If
      If Not IsNull(rsWell.Fields("GL_Elevation").Value) Then
         sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("GL_Elevation").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "GL_Elevation") & ")"
         DataValueText sTxt, vbTable.Cell(6, 4).Range
      Else
         DataValueText "", vbTable.Cell(6, 4).Range
      End If
      If Not IsNull(rsWell.Fields("Water_Depth").Value) Then
         sTxt = Format(cu.getX("Well_Table", "Water_Depth", rsWell.Fields("Water_Depth").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Water_Depth") & ")"
         DataValueText sTxt, vbTable.Cell(7, 4).Range
      End If
      DataValueText "", vbTable.Cell(8, 4).Range
      DataValueText "", vbTable.Cell(9, 4).Range

End Sub

Public Sub ParticipatingInterests(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10

   sSQL = " SELECT Partner, Block_Interest, Participating_Interest "
   sSQL = sSQL & " FROM Well_Partner_Table"
   sSQL = sSQL & " WHERE  HoleID = " & SqlChar(HoleId)
   sSQL = sSQL & " ORDER BY Partner" 'Participating_Interest DESC"
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
'      Set vbFrame = vbSection.Range.Frames.Add(vbRange)
   
   
'      Set vbBookmark = .ActiveDocument.Bookmarks.Add("ParticipatingInterests", vbRange)
'      vbBookmark.Range.InsertAfter "Participating Interests:" & vbCrLf
   
'      vbRange.End = vbRange.Start
'      Set vbTable = vbBookmark.Range.Tables.Add(vbRange, NumRows:=1, NumColumns:=1)
   Set vbTable = Nothing
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   lRow = 1
   'Set vbRange = vbFrame.Range
   'vbRange.Start = vbRange.End
   'Set vbTable = vbFrame.Range.Tables.Add(vbRange, 1, 1)
   vbTable.Cell(lRow, 1).Width = (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin) / 2
   
   SectionHeaderText CHDR_PARTICIPATING_INTERESTS, vbTable.Cell(lRow, 1).Range, iLevel
   Border vbTable.Cell(lRow, 1).Range
   
   'vbTable.AutoFormat wdTableFormatColorful2
   
   Set vbRange = vbTable.Range
   vbRange.Start = vbRange.End
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
   lRow = lRow + 1
   With vbTable
      .Cell(lRow, 1).Width = .Cell(lRow - 1, 1).Width * 0.6
      .Cell(lRow, 2).Width = .Cell(lRow - 1, 1).Width - .Cell(lRow, 1).Width
      
   End With
   'vbFrame.WidthRule = wdFrameAuto
   'vbFrame.HeightRule = wdFrameAuto
   
   'Border the headers
   vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
   vbRange.End = vbTable.Cell(lRow, 2).Range.End
   'Border vbRange
   
   
   DataHeaderText "Joint Venture Partner", vbTable.Cell(lRow, 1).Range
   
   'vbTable.Rows(2).Cells(2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
   DataHeaderText "Interest %", vbTable.Cell(lRow, 2).Range
   
   If Not rs.EOF Then
      rs.MoveFirst
   Else
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
   End If
   
   Do While Not rs.EOF
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
      lRow = lRow + 1
      With vbTable
         .Cell(lRow, 1).Width = .Cell(lRow - 1, 1).Width
         .Cell(lRow, 2).Width = .Cell(lRow - 1, 2).Width
         
         If Not IsNull(rs.Fields("Partner").Value) Then
            DataValueText rs.Fields("Partner").Value, .Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Participating_Interest").Value) Then
            DataValueText Format(rs.Fields("Participating_Interest").Value, "0.000"), .Cell(lRow, 2).Range
         End If
         rs.MoveNext
      End With
   Loop

   'Border the data
   vbRange.Start = vbTable.Cell(2, 1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange

End Sub


Public Sub PrimaryDates(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTable = Nothing
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   lRow = 1
   vbTable.Cell(lRow, 1).Width = (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin) / 2
   
   Border vbTable.Cell(lRow, 1).Range
   SectionHeaderText CHDR_PRIMARY_DATES, vbTable.Cell(lRow, 1).Range, iLevel
   
   Set vbRange = vbTable.Range
   vbRange.Start = vbRange.End
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 4, 2)
   
   vbTable.Rows(2).Cells(1).Width = vbTable.Rows(1).Cells(1).Width * 0.5
   vbTable.Rows(2).Cells(2).Width = vbTable.Rows(1).Cells(1).Width - vbTable.Rows(2).Cells(1).Width
   vbTable.Rows(3).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
   vbTable.Rows(3).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
   vbTable.Rows(4).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
   vbTable.Rows(4).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
   vbTable.Rows(5).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
   vbTable.Rows(5).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
   
   'Border the data
   vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
   vbRange.End = vbTable.Range.End
   Border vbRange
   
   DataHeaderText "Date Rig On Contract:", vbTable.Cell(2, 1).Range
   DataHeaderText "Date Rig On Location:", vbTable.Cell(3, 1).Range
   DataHeaderText "Date Rig Released:", vbTable.Cell(4, 1).Range
   DataHeaderText "Date Rig Off Contract:", vbTable.Cell(5, 1).Range
   
   sSQL = "SELECT DateOnContract, Date_on_Location, Date_Finished, DateOffContract"
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("DateOnContract").Value) Then
            DataValueText Format(rs.Fields("DateOnContract").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(2, 2).Range
         Else
            DataValueText "", vbTable.Cell(2, 2).Range
         End If
         If Not IsNull(rs.Fields("Date_on_Location").Value) Then
            DataValueText Format(rs.Fields("Date_on_Location").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(3, 2).Range
         Else
            DataValueText "", vbTable.Cell(3, 2).Range
         End If
         If Not IsNull(rs.Fields("Date_Finished").Value) Then
            DataValueText Format(rs.Fields("Date_Finished").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(4, 2).Range
         Else
            DataValueText "", vbTable.Cell(4, 2).Range
         End If
         If Not IsNull(rs.Fields("DateOffContract").Value) Then
            DataValueText Format(rs.Fields("DateOffContract").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(5, 2).Range
         Else
            DataValueText "", vbTable.Cell(5, 2).Range
         End If
      Else
         DataValueText "", vbTable.Cell(2, 2).Range
         DataValueText "", vbTable.Cell(3, 2).Range
         DataValueText "", vbTable.Cell(4, 2).Range
         DataValueText "", vbTable.Cell(5, 2).Range
      End If
   Else
      DataValueText "", vbTable.Cell(2, 2).Range
      DataValueText "", vbTable.Cell(3, 2).Range
      DataValueText "", vbTable.Cell(4, 2).Range
      DataValueText "", vbTable.Cell(5, 2).Range
   End If
   
End Sub


Public Sub WellSectionDates(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   sSQL = "SELECT Spud_Date,Date_TD_Reached "
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = 1
      vbTable.Cell(lRow, 1).Width = (vbSection.PageSetup.PageWidth - vbSection.PageSetup.LeftMargin - vbSection.PageSetup.RightMargin) / 2
      SectionHeaderText CHDR_WELL_SECTION_DATES, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 2)
      
      vbTable.Rows(2).Cells(1).Width = vbTable.Rows(1).Cells(1).Width * 0.5
      vbTable.Rows(2).Cells(2).Width = vbTable.Rows(1).Cells(1).Width - vbTable.Rows(2).Cells(1).Width
      vbTable.Rows(3).Cells(1).Width = vbTable.Rows(2).Cells(1).Width
      vbTable.Rows(3).Cells(2).Width = vbTable.Rows(2).Cells(2).Width
      
      'Border the data
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      
      DataHeaderText "Spud Date / Kick Off Date and Time", vbTable.Cell(2, 1).Range
      DataHeaderText "Date / Time TD Reached", vbTable.Cell(2, 2).Range
      
      If rs.State = adStateOpen Then
         If Not rs.EOF Then
            If Not IsNull(rs.Fields("Spud_Date").Value) Then
               DataValueText Format(rs.Fields("Spud_Date").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(3, 1).Range
            Else
               DataValueText "", vbTable.Cell(3, 1).Range
            End If
            If Not IsNull(rs.Fields("Date_TD_Reached").Value) Then
               DataValueText Format(rs.Fields("Date_TD_Reached").Value, "dd-Mmm-yyyy HH:mm"), vbTable.Cell(3, 2).Range
            Else
               DataValueText "", vbTable.Cell(3, 2).Range
            End If
         Else
            DataValueText "", vbTable.Cell(3, 1).Range
            DataValueText "", vbTable.Cell(3, 2).Range
         End If
      Else
         DataValueText "", vbTable.Cell(3, 1).Range
         DataValueText "", vbTable.Cell(3, 2).Range
      End If
      
End Sub


Public Sub WellStatus(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim sTxt As String
Dim cu As Geol_UOM.UOM


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10

   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

   If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      sSQL = "SELECT Class_Name AS Status "
      sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS "
      sSQL = sSQL & " FROM  Well_Table, LU_Well_Classification "
      sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
      sSQL = sSQL & " AND Well_Table.StatusID = LU_Well_Classification.WellClassID (+) "
   Else
      sSQL = "SELECT Class_Name AS Status, "
      sSQL = sSQL & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS "
      sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
         & " WHERE Seq = " & SqlGUID(WellID)
   End If
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
      

      'Status
      '=======
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_WELL_STATUS, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 3, 2)
      
      'Border the data
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      
      DataHeaderText "Current Status", vbTable.Cell(2, 1).Range
      DataHeaderText "Pre-Drill TD", vbTable.Cell(3, 1).Range
      DataHeaderText "Post-Drill TD", vbTable.Cell(4, 1).Range
      
      'DataValueText "StatusID", vbTable.Cell(2, 2).Range
      If rs.State = adStateOpen Then
         If Not rs.EOF Then
            If Not IsNull(rs.Fields("Status").Value) Then
               DataValueText rs.Fields("Status").Value, vbTable.Cell(2, 2).Range
            Else
               DataValueText "", vbTable.Cell(2, 2).Range
            End If
            If Not IsNull(rs.Fields("Planned_TD").Value) Then
               sTxt = Format(cu.getX("Well_Table", "Planned_TD", rs.Fields("Planned_TD").Value), "0.0")
               sTxt = sTxt & " " & cu.Label("Well_Table", "Planned_TD") & " MDRT"
               If Not IsNull(rs.Fields("Planned_TVDSS").Value) Then
                  sTxt = sTxt & " (-" & Format(cu.getX("Well_Table", "Planned_TVDSS", rs.Fields("Planned_TVDSS").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("Well_Table", "Planned_TVDSS") & " TVDSS"
                  sTxt = sTxt & ")"
               End If
               DataValueText sTxt, vbTable.Cell(3, 2).Range
            Else
               DataValueText "", vbTable.Cell(3, 2).Range
            End If
            'DataValueText "Planned_TD" & "Planned_TVDSS", vbTable.Cell(3, 2).Range
            'DataValueText "Post_Drill_TD" & "Post_Drill_TVDSS", vbTable.Cell(4, 2).Range
            
            If Not IsNull(rs.Fields("Post_Drill_TD").Value) Then
               sTxt = Format(cu.getX("Well_Table", "Post_Drill_TD", rs.Fields("Post_Drill_TD").Value), "0.0")
               sTxt = sTxt & " " & cu.Label("Well_Table", "Post_Drill_TD") & " MDRT"
               If Not IsNull(rs.Fields("Post_Drill_TVDSS").Value) Then
                  sTxt = sTxt & " (-" & Format(cu.getX("Well_Table", "Post_Drill_TVDSS", rs.Fields("Post_Drill_TVDSS").Value), "0.0")
                  sTxt = sTxt & " " & cu.Label("Well_Table", "Post_Drill_TVDSS") & " TVDSS"
                  sTxt = sTxt & ")"
               End If
               DataValueText sTxt, vbTable.Cell(4, 2).Range
            Else
               DataValueText "", vbTable.Cell(4, 2).Range
            End If
         
         Else
            DataValueText "", vbTable.Cell(2, 2).Range
            DataValueText "", vbTable.Cell(3, 2).Range
            DataValueText "", vbTable.Cell(4, 2).Range
         End If
      Else
         DataValueText "", vbTable.Cell(2, 2).Range
         DataValueText "", vbTable.Cell(3, 2).Range
         DataValueText "", vbTable.Cell(4, 2).Range
      End If
         
End Sub


Public Sub CasingSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sParentFilter As String
Dim lVar As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

      ' Get all of the casings for this well
      sSQL = "SELECT WCAuto, HoleID, Seq, String, Shoe, Weight, Casing_ID, " _
        & " Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
        & " Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
        & " Test_Depth, TestDateTime, CsgSetDateTime" _
        & " FROM Well_Casing_Table " _
        & " WHERE HoleID = " & SqlGUID(HoleId)
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
      If UBound(ParentHoles, 2) > 0 Then
          For lVar = 1 To UBound(ParentHoles, 2)
              If Not IsNull(ParentHoles(2, lVar)) Then
                  sParentFilter = sParentFilter _
                      & " OR (Well_Casing_Table.HoleID = " & SqlGUID(ParentHoles(1, lVar)) _
                      & " AND Well_Casing_Table.Shoe <= " _
                      & ParentHoles(2, lVar) & ") "
              End If
          Next lVar
      End If
      sSQL = sSQL & sParentFilter & " ORDER BY Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_CASING_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 3)
      
      DataHeaderText "Casing String", vbTable.Cell(2, 1).Range
      DataHeaderText "MDRT", vbTable.Cell(2, 2).Range
      DataHeaderText "TVDRT", vbTable.Cell(2, 3).Range
      
      DataHeaderText "", vbTable.Cell(3, 1).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe") & ")", vbTable.Cell(3, 2).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe_Depth_TVDRT") & ")", vbTable.Cell(3, 3).Range
      
      lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
         
         If Not IsNull(rs.Fields("String").Value) Then
            DataValueText rs.Fields("String").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Shoe").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Shoe", rs.Fields("Shoe").Value), "0.0"), vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Shoe_Depth_TVDRT").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Shoe_Depth_TVDRT", rs.Fields("Shoe_Depth_TVDRT").Value), "0.0"), vbTable.Cell(lRow, 3).Range
         End If
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
End Sub


Public Sub HoleSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sParentFilter As String
Dim lVar As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

      ' Get all of the casings for this well
      sSQL = "SELECT WCAuto, HoleID, Seq, String, Shoe, Weight, Casing_ID, " _
        & " Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
        & " Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
        & " Test_Depth, TestDateTime, CsgSetDateTime" _
        & " FROM Well_Casing_Table " _
        & " WHERE HoleID = " & SqlGUID(HoleId)
   
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
      If UBound(ParentHoles, 2) > 0 Then
          For lVar = 1 To UBound(ParentHoles, 2)
              If Not IsNull(ParentHoles(2, lVar)) Then
                  sParentFilter = sParentFilter _
                      & " OR (Well_Casing_Table.HoleID = " & SqlGUID(ParentHoles(1, lVar)) _
                      & " AND Well_Casing_Table.Shoe <= " _
                      & ParentHoles(2, lVar) & ") "
              End If
          Next lVar
      End If
      sSQL = sSQL & sParentFilter & " ORDER BY Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_HOLE_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 3)
      
      DataHeaderText "Hole Size", vbTable.Cell(2, 1).Range
      DataHeaderText "Total Depth MDRT", vbTable.Cell(2, 2).Range
      DataHeaderText "Total Depth TVDRT", vbTable.Cell(2, 3).Range
      
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Size") & ")", vbTable.Cell(3, 1).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Depth") & ")", vbTable.Cell(3, 2).Range
      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Depth_TVDRT") & ")", vbTable.Cell(3, 3).Range
      
      lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
         
         If Not IsNull(rs.Fields("Hole_Size").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Size", rs.Fields("Hole_Size").Value), "0.000"), vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Hole_Depth").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Depth", rs.Fields("Hole_Depth").Value), "0.0"), vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Hole_Depth_TVDRT").Value) Then
            DataValueText Format(cu.getX("Well_Casing_Table", "Hole_Depth_TVDRT", rs.Fields("Hole_Depth_TVDRT").Value), "0.0"), vbTable.Cell(lRow, 3).Range
         End If
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
End Sub


Public Sub WellCompletionDetails(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sParentFilter As String
Dim lVar As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

      sSQL = "SELECT PTAuto, HoleID, Seq, Plug_Number, Bottom, Top_Plug, Comments " _
         & "FROM Well_Abandonment_Plug_Table " _
         & "WHERE HoleId = " & SqlGUID(HoleId) _
         & "ORDER BY Seq ASC"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_WELL_COMPLETION_DETAILS, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 4)
      
      DataHeaderText "Plug #", vbTable.Cell(2, 1).Range
      DataHeaderText "From", vbTable.Cell(2, 2).Range
      DataHeaderText "To", vbTable.Cell(2, 3).Range
      DataHeaderText "Comments", vbTable.Cell(2, 4).Range
      
      DataHeaderText "", vbTable.Cell(3, 1).Range
      DataHeaderText "(" & cu.Label("Well_Abandonment_Plug_Table", "Top_Plug") & ")", vbTable.Cell(3, 2).Range
      DataHeaderText "(" & cu.Label("Well_Abandonment_Plug_Table", "Bottom") & ")", vbTable.Cell(3, 3).Range
      DataHeaderText "", vbTable.Cell(3, 4).Range
      
      lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
         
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
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
End Sub


Public Sub FormationTops(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sParentFilter As String
Dim lVar As Long
Dim bUseThicknesTVT As Boolean
Dim sRigRTAboveDatum As Single
Dim sCurrHoleID As String
Dim lRowData As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load

   sRigRTAboveDatum = 0
   
   sSQL = "SELECT Rig_RT_Above_Datum FROM  Well_Table WHERE Seq = " & SqlGUID(WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   If Not rs.EOF Then
      If Not IsNull(rs.Fields("Rig_RT_above_Datum").Value) Then
         sRigRTAboveDatum = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.Fields("Rig_RT_above_Datum").Value)
      End If
   End If
      
   bUseThicknesTVT = False
   
   Set rs = New ADODB.Recordset
   sSQL = "SELECT FormationThicknessTVT FROM tblAdmin "
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If rs.Fields("FormationThicknessTVT").Value <> 0 Then
            bUseThicknesTVT = True
         End If
      End If
   End If
      
      sSQL = "SELECT FTAuto, HoleId, Seq, " _
         & " Depth_Prognosis_MD, Depth_Prognosis_TVD, " _
         & " Actual_Prognosis_MD , Actual_Prognosis_TVD, ThicknessTVT, " _
         & " ThicknessMD, Picks_Based_On, Well_Formation_Tops_Table.Comments, Formation_Name, UserSetName " _
         & " FROM Well_Formation_Tops_Table, LU_Formations, LU_UserSet " _
         & " WHERE HoleId = " & SqlGUID(HoleId) _
         & " AND Well_Formation_Tops_Table.UserSetID = " & Cur_UserSet _
         & " AND Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID"
      sSQL = sSQL & " AND Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID"

  
      ' build parent hole filter to make top-hole data visible (& read only!)
      sParentFilter = ""
      If UBound(ParentHoles, 2) > 0 Then
         For lVar = 1 To UBound(ParentHoles, 2)
            If Not IsNull(ParentHoles(2, lVar)) Then
               sParentFilter = sParentFilter _
                  & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(ParentHoles(1, lVar)) _
                  & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ParentHoles(2, lVar)) _
                  & "   OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", ParentHoles(2, lVar)) _
                  & " ) AND Well_Formation_Tops_Table.UserSetID = " & Cur_UserSet
               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID "
               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID "

               sParentFilter = sParentFilter & ")"
            End If
         Next
      End If
    
      sSQL = sSQL & sParentFilter & " ORDER BY Seq"
      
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
sSQL = sSQL & "     tblSideTrack.WellID = " & SqlGUID(WellID)
'sSQL = sSQL & " AND LU_UserSet.UserSetName = " & sqlchar("Wellsite Geologists")
sSQL = sSQL & " AND LU_UserSet.UserSetID = " & Cur_UserSet
sSQL = sSQL & " ORDER by sidetrack,welltype,Well_Formation_Tops_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = 1
      SectionHeaderText CHDR_FORMATION_TOPS, vbTable.Cell(lRow, 1).Range, iLevel
      Border vbTable.Cell(lRow, 1).Range
      
      
      sCurrHoleID = ""
      lRowData = 0
      
      'lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
      End If
      Do While Not rs.EOF
         If rs.Fields("HoleID").Value <> sCurrHoleID Then
            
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
            
            If Not IsNull(rs.Fields("WellType").Value) Then
               If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
                  Set vbRange = vbTable.Range
                  vbRange.Start = vbRange.End
                  Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
                  lRow = lRow + 1
                  
                  Border vbRange
                  DataHeaderText rs.Fields("WellType").Value, vbTable.Cell(lRow, 1).Range
               End If
            End If
            
            sCurrHoleID = rs.Fields("HoleID").Value
         
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 6)
            lRow = lRow + 1
            
            'Border the headers
            vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
            vbRange.End = vbTable.Range.End
            Border vbRange
            
            DataHeaderText "Formation Name", vbTable.Cell(lRow, 1).Range
            DataHeaderText "MDRT", vbTable.Cell(lRow, 2).Range
            DataHeaderText "TVDRT", vbTable.Cell(lRow, 3).Range
            DataHeaderText "TVDSS", vbTable.Cell(lRow, 4).Range
            DataHeaderText "Thickness", vbTable.Cell(lRow, 5).Range
            DataHeaderText "Comments", vbTable.Cell(lRow, 6).Range
            
            DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_MD") & ")", vbTable.Cell(lRow + 1, 2).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 1, 3).Range
            DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 1, 4).Range
            If bUseThicknesTVT Then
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
         
         If Not IsNull(rs.Fields("Formation_Name").Value) Then
            DataValueText rs.Fields("Formation_Name").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_MD").Value) Then
            DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.Fields("Actual_Prognosis_MD").Value), "0.0"), vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then
            DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value), "0.0"), vbTable.Cell(lRow, 3).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then '-sRigRTAboveDatum
            DataValueText "-" & Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value) - sRigRTAboveDatum, "0.0"), vbTable.Cell(lRow, 4).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 4).Range
         End If
         If bUseThicknesTVT Then
            If Not IsNull(rs.Fields("ThicknessTVT").Value) Then
               DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessTVT", rs.Fields("ThicknessTVT").Value), "0.0"), vbTable.Cell(lRow, 5).Range
            Else
               DataValueText "-", vbTable.Cell(lRow, 5).Range
            End If
         Else
            If Not IsNull(rs.Fields("ThicknessMD").Value) Then
               DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessMD", rs.Fields("ThicknessMD").Value), "0.0"), vbTable.Cell(lRow, 5).Range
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
      DataValueText "", vbTable.Cell(lRow, 1).Range
   
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 2)
      lRow = lRow + 1
      Border vbTable.Rows(lRow).Range
      
      DataHeaderText "Prepared by:", vbTable.Cell(lRow + 1, 1).Range
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      vbSection.Range.Start = vbSection.Range.End
      
      DataHeaderText "Prepared by:", vbTable.Cell(lRow + 1, 1).Range
      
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
      
End Sub


Public Sub WirelineLogging_TemperatureSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rsHeader As ADODB.Recordset
Dim rsDetail As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sTxt As String
Dim sCurrWHAuto As String
Dim lRowData As Long
Dim sngTemp As Single


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load
      
      sSQL = "SELECT WHAuto, Suite, Bit_Size" _
         & " FROM  Wireline_Header_Table " _
         & " WHERE HoleId = " & SqlGUID(HoleId) _
         & " ORDER BY Dates, Suite"
      
      RWEB_Open
      Set rsHeader = New ADODB.Recordset
      rsHeader.CursorLocation = adUseClient
      rsHeader.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsHeader.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_WIRELINE_LOGGING_TEMPERATURE_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      lRow = 1
      
      sCurrWHAuto = ""
      
      Do While Not rsHeader.EOF
      
         If rsHeader.Fields("WHAuto").Value <> sCurrWHAuto Then
            
            If sCurrWHAuto <> "" Then
               'Border previous data
               'vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
               
               'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
               'vbRange.End = vbTable.Range.End
               'Border vbRange
            
               Set vbRange = vbTable.Range
               vbRange.Start = vbRange.End
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               
               lRow = lRow + 1
            End If
            
            sCurrWHAuto = rsHeader.Fields("WHAuto").Value
         End If
         
         'Logging Suite
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
         lRow = lRow + 1
         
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
         rsDetail.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rsDetail.ActiveConnection = Nothing
         RWEB_Close
         
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         lRow = lRow + 1
         
         DataHeaderText "Date Mud Check:", vbTable.Cell(lRow, 1).Range
         DataHeaderText "Date/Time Circ. Stopped:", vbTable.Cell(lRow, 3).Range
         DataHeaderText "Circ. Time:", vbTable.Cell(lRow, 5).Range
         
         If Not rsDetail.EOF Then
            If Not IsNull(rsDetail.Fields("Date_Mud_Check").Value) Then
               DataValueText Format(rsDetail.Fields("Date_Mud_Check").Value, "dd-Mmm-yyyy"), vbTable.Cell(3, 2).Range
            End If
            If Not IsNull(rsDetail.Fields("Date_Time_Circ_Stopped").Value) Then
               DataValueText Format(rsDetail.Fields("Date_Time_Circ_Stopped").Value, "dd-Mmm-yyyy hh:mm"), vbTable.Cell(3, 4).Range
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
         rsDetail.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
         End If
         
         Do While Not rsDetail.EOF
            
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
            
            lRow = lRow + 1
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

End Sub


Public Sub WirelinePressureSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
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
Dim lVar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = 1
      SectionHeaderText CHDR_WIRELINE_PRESSURE_SUMMARY, vbTable.Cell(lRow, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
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
      sSQL = sSQL & " AND Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            lVar = lVar + 1
            ReDim Preserve sPressureResult(lVar)
            sPressureResult(lVar) = rs.Fields("Pretest_Result").Value
            
            rs.MoveNext
         Loop
      End If
      
      If UBound(sPressureResult) = 0 Then
         GoTo exit_sub
      End If
      
      sSQL = "SELECT Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,Pretest_Result,COUNT(Pretest_Result) CountResult"
      sSQL = sSQL & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table, Wireline_Header_Table"
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,"
      sSQL = sSQL & "          Wireline_Pressure_Data_Table.WRAuto,Pretest_Result"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lVar = lVar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lVar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lVar) = rs.Fields("Suite").Value
               sPressureSummary(3, lVar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("Pretest_Result").Value Then
                  sPressureSummary(3 + iPressureType, lVar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lVar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lVar = 1 To UBound(sPressureResult) + 1
         If lVar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lVar + 1).Range
            
         End If
      Next lVar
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
         For lVar = 1 To UBound(sPressureSummary)
            If lVar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lVar, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
               'lVar = lVar + 1
            ElseIf lVar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = "Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
            ElseIf lVar = 3 Then
               'lVar = lVar + 1
            Else
               If lVar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               Else
                  DataHeaderText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               End If
            End If
               
            Border vbTable.Cell(lRow + iPressureType, lVar).Range
         
         Next lVar
      Next
      
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      For lVar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lVar).Width = vbTable.Cell(4, lVar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lVar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lVar).Width = vbTable.Cell(lRow - 1, lVar + 1).Width
         Border vbTable.Cell(lRow, lVar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lVar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lVar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lVar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn

exit_sub:
   Exit Sub
End Sub


Public Sub SidewallCoreShotSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
'Dim sTxt As String
Dim sCurrWRAuto As String
Dim lRowData As Long
'Dim sngTemp As Single


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_SIDEWALL_CORE_SHOT_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      sSQL = "SELECT SWC_Shot_Table.WRAuto, SWC_Shot_Table.SWC_Number, SWC_Shot_Table.SWC_Depth, SWC_Shot_Table.Shot_Type, "
      sSQL = sSQL & " SWC_Shot_Table.Result, SWC_Shot_Table.Comments, SWC_Shot_Table.Summary, Wireline_Run_Table.Run_Number, "
      sSQL = sSQL & " Wireline_Run_Table.Run_Date, Wireline_Run_Table.Tool_String, Wireline_Header_Table.Suite, "
      sSQL = sSQL & " tblSideTrack.WellID , tblSideTrack.WellType "
      sSQL = sSQL & " FROM ((SWC_Shot_Table INNER JOIN Wireline_Run_Table ON "
      sSQL = sSQL & "       SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto) "
      sSQL = sSQL & "   INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto) "
      sSQL = sSQL & "   INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleId = tblSideTrack.HoleId "
      sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(WellID)
      sSQL = sSQL & " ORDER BY Suite,Run_Number,SWC_Number "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      lRow = 1
      sCurrWRAuto = ""
      
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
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
            End If
            
            sCurrWRAuto = rs.Fields("WRAuto").Value
            
            'Header Section
            
            'Logging Suite
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 4)
            
            lRow = lRow + 1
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
            
            'Border the headings
            lRow = lRow + 2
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
         
         If Not IsNull(rs.Fields("SWC_Number").Value) Then
            DataValueText rs.Fields("SWC_Number").Value, vbTable.Cell(lRow, 1).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 1).Range
         End If
         
         If Not IsNull(rs.Fields("SWC_Depth").Value) Then
            DataValueText cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), vbTable.Cell(lRow, 2).Range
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
      
End Sub


Public Sub SidewallCoreRecoveryTabularSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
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
Dim lVar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_SIDEWALL_CORE_RECOVERY_TABULAR_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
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
      sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " AND SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND Wireline_Header_Table.HoleId = tblSideTrack.HoleId"
      sSQL = sSQL & " AND Result IS NOT NULL"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            lVar = lVar + 1
            ReDim Preserve sPressureResult(lVar)
            sPressureResult(lVar) = rs.Fields("Result").Value
            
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
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
      sSQL = sSQL & " AND SWC_Shot_Table.WRAuto=Wireline_Run_Table.WRAuto "
      sSQL = sSQL & " AND Result IS NOT NULL "
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,SWC_Shot_Table.WRAuto,Result "
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lVar = lVar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lVar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lVar) = rs.Fields("Suite").Value
               sPressureSummary(3, lVar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("Result").Value Then
                  sPressureSummary(3 + iPressureType, lVar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lVar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lVar = 1 To UBound(sPressureResult) + 1
         If lVar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lVar + 1).Range
            
         End If
      Next lVar
      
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
         For lVar = 1 To UBound(sPressureSummary)
            If lVar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lVar + 1, iPressureType) '& " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
               
               'lVar = lVar + 1
            ElseIf lVar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
               'lVar = lVar + 1
            ElseIf lVar = 3 Then
               'vbTable.Cell(lRow, lVar).Width = 0
            Else
               If lVar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               Else
                  DataHeaderText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               End If
            End If
            
            Border vbTable.Cell(lRow + iPressureType, lVar).Range
         
         Next lVar
      Next
      
      'vbTable.Cell(4, 3).Width = 0
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      
      For lVar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lVar).Width = vbTable.Cell(4, lVar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lVar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lVar).Width = vbTable.Cell(lRow - 1, lVar + 1).Width
         Border vbTable.Cell(lRow, lVar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lVar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lVar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lVar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn
      
exit_sub:
   Exit Sub
End Sub


Public Sub RotaryCoringSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
'Dim sTxt As String
Dim sCurrWRAuto As String
Dim lRowData As Long
'Dim sngTemp As Single


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_ROTARY_CORING_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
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
      sSQL = sSQL & " WHERE tblSidetrack.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " ORDER BY Suite,Run_Number,coreno"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      lRow = 1
      sCurrWRAuto = ""
      
      
      'lRow = 6
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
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
            End If
         
            sCurrWRAuto = rs.Fields("WRAuto").Value
         
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 4)
            lRow = lRow + 1
            
            'Border the headers
            vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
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

End Sub


Public Sub RotaryCoreRecoveryTabularSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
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
Dim lVar As Long
Dim lColumn As Long


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_ROTARY_CORE_RECOVERY_TABULAR_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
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
      sSQL = sSQL & " AND tblSidetrack.HoleID=" & SqlGUID(HoleId)
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      ReDim sPressureResult(0)
      
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            lVar = lVar + 1
            ReDim Preserve sPressureResult(lVar)
            sPressureResult(lVar) = rs.Fields("rec_quality").Value
            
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
      sSQL = sSQL & " WHERE Wireline_Header_Table.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " AND tblMcores.WRAuto=Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " GROUP BY Wireline_Header_Table.Suite,Wireline_Run_Table.Seq,Wireline_Run_Table.WRAuto,Run_Number,tblMcores.WRAuto,rec_quality"
      sSQL = sSQL & " ORDER BY Wireline_Header_Table.Suite,Wireline_Run_Table.seq"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      

      nPressureTypes = UBound(sPressureResult)
      ReDim sPressureSummary(UBound(sPressureResult) + 4, 0)
      sCurWRAuto = ""
      If rs.State <> adStateClosed Then
         lVar = 0
         Do While Not rs.EOF
            If sCurWRAuto <> rs.Fields("WRAuto").Value Then
               lVar = lVar + 1
            sngTotal = 0
            ReDim Preserve sPressureSummary(UBound(sPressureResult) + 4, lVar)
               sCurWRAuto = rs.Fields("WRAuto").Value
               sPressureSummary(2, lVar) = rs.Fields("Suite").Value
               sPressureSummary(3, lVar) = rs.Fields("Run_Number").Value
            
            End If
            
            For iPressureType = 1 To nPressureTypes
               If sPressureResult(iPressureType) = rs.Fields("rec_quality").Value Then
                  sPressureSummary(3 + iPressureType, lVar) = rs.Fields("CountResult").Value
                  sngTotal = sngTotal + CSng(rs.Fields("CountResult").Value)
                  Exit For
               End If
            Next
            sPressureSummary(nPressureTypes + 4, lVar) = sngTotal
            
            rs.MoveNext
         Loop
      End If
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureResult) + 2)
      lRow = lRow + 1
      For lVar = 1 To UBound(sPressureResult) + 1
         If lVar <> UBound(sPressureResult) + 1 Then
            'DataValueText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
            TableHeaderText sPressureResult(lVar), vbTable.Cell(lRow, lVar + 1).Range
         Else
            TableHeaderText "Total", vbTable.Cell(lRow, lVar + 1).Range
            
         End If
      Next lVar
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
         For lVar = 1 To UBound(sPressureSummary)
            If lVar = 1 Then
               sTxt = "Suite # " & sPressureSummary(lVar + 1, iPressureType) '& " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
               'lVar = lVar + 1
            ElseIf lVar = 2 Then
               'sTxt = "Suite # " & sPressureSummary(lVar, iPressureType) & " Run " & sPressureSummary(lVar + 1, iPressureType)
               sTxt = " Run " & sPressureSummary(lVar + 1, iPressureType)
               DataHeaderText sTxt, vbTable.Cell(lRow + iPressureType, lVar).Range
               'lVar = lVar + 1
            ElseIf lVar = 3 Then
               '
            Else
               If lVar <> UBound(sPressureSummary) Then
                  DataValueText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               Else
                  DataHeaderText sPressureSummary(lVar, iPressureType), vbTable.Cell(lRow + iPressureType, lVar).Range
               End If
            End If
         
            Border vbTable.Cell(lRow + iPressureType, lVar).Range
         
         Next lVar
      Next
      
      vbTable.Cell(3, 1).Width = vbTable.Cell(4, 1).Width + vbTable.Cell(4, 2).Width + vbTable.Cell(4, 3).Width
      For lVar = 2 To vbTable.Rows(3).Cells.Count
         vbTable.Cell(3, lVar).Width = vbTable.Cell(4, lVar + 1).Width
      Next
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, UBound(sPressureSummary) - 1)
      lRow = vbTable.Rows.Count
      DataHeaderText "Total", vbTable.Cell(lRow, 1).Range
      vbTable.Cell(lRow, 1).Width = vbTable.Cell(lRow - 1, 1).Width + vbTable.Cell(lRow - 1, 2).Width
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
      Border vbTable.Cell(lRow, 1).Range
      
      For lVar = 2 To vbTable.Rows(lRow).Cells.Count
         vbTable.Cell(lRow, lVar).Width = vbTable.Cell(lRow - 1, lVar + 1).Width
         Border vbTable.Cell(lRow, lVar).Range
      Next
      
      For lColumn = 3 To vbTable.Rows(lRow).Cells.Count
         sngTotal = 0
         For lVar = 4 To lRow - 1
            Set vbRange = vbTable.Cell(lVar, lColumn + 1).Range
            vbRange.End = vbRange.End - 1
            On Error Resume Next
            sngTotal = sngTotal + Format(vbRange.Text, "0")
            On Error GoTo 0
         Next lVar
         DataHeaderText CStr(sngTotal), vbTable.Cell(lRow, lColumn).Range
      Next lColumn

exit_sub:
   Exit Sub
   
End Sub


Public Sub LWDSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sTxt As String
'Dim sCurrWRAuto As String
'Dim lRowData As Long
'Dim sngTemp As Single
Dim sngCut As Single
Dim sngEnd As Single
Dim sngStart As Single


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_MWD_FEWD_INTERVAL_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      sSQL = " SELECT tblSideTrack.WellID,tblSideTrack.WellType,LWD_HEADER.RunNo,LWD_HEADER.ToolString_Desc, "
      sSQL = sSQL & " LWD_HEADER.Comments , BitRunData.DepthIn, BitRunData.DepthOut "
      sSQL = sSQL & " FROM (tblSideTrack INNER JOIN LWD_HEADER ON "
      sSQL = sSQL & "      LWD_HEADER.Hole_ID=tblSideTrack.HoleID) "
      sSQL = sSQL & "     INNER JOIN BitRunData ON LWD_HEADER.BitRun_ID=BitRunData.BitRun_ID "
      'sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(WellID)
      sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(HoleId)
      sSQL = sSQL & " ORDER BY DepthIn"
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 3, 6)
      
      'Border the headers
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      DataHeaderText "Run", vbTable.Cell(2, 1).Range
      DataHeaderText "Tool Description", vbTable.Cell(2, 2).Range
      DataHeaderText "Start", vbTable.Cell(2, 3).Range
      DataHeaderText "End", vbTable.Cell(2, 4).Range
      DataHeaderText "Interval", vbTable.Cell(2, 5).Range
      DataHeaderText "Comments", vbTable.Cell(2, 6).Range
      
      DataHeaderText "", vbTable.Cell(3, 1).Range
      DataHeaderText "", vbTable.Cell(3, 2).Range
      DataHeaderText "Interval", vbTable.Cell(3, 3).Range
      DataHeaderText "Interval", vbTable.Cell(3, 4).Range
      DataHeaderText "Logged", vbTable.Cell(3, 5).Range
      DataHeaderText "", vbTable.Cell(3, 6).Range
      
      DataHeaderText "", vbTable.Cell(4, 1).Range
      DataHeaderText "", vbTable.Cell(4, 2).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthIn") & ")", vbTable.Cell(4, 3).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthOut") & ")", vbTable.Cell(4, 4).Range
      DataHeaderText "(" & cu.Label("BitRunData", "DepthIn") & ")", vbTable.Cell(4, 5).Range
      DataHeaderText "", vbTable.Cell(4, 6).Range
      
      lRow = 5
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
         
         If Not IsNull(rs.Fields("RunNo").Value) Then
            DataValueText rs.Fields("RunNo").Value, vbTable.Cell(lRow, 1).Range
         End If
         If Not IsNull(rs.Fields("ToolString_Desc").Value) Then
            DataValueText rs.Fields("ToolString_Desc").Value, vbTable.Cell(lRow, 2).Range
         End If
         sngStart = 0: sngEnd = 0
         If Not IsNull(rs.Fields("DepthIn").Value) Then
            sngStart = cu.getX("BitRunData", "DepthIn", rs.Fields("DepthIn").Value)
            sTxt = Format(sngStart, "0.0")
            DataValueText sTxt, vbTable.Cell(lRow, 3).Range
         End If
         sTxt = sTxt & " - "
         If Not IsNull(rs.Fields("DepthOut").Value) Then
            sngEnd = cu.getX("BitRunData", "DepthOut", rs.Fields("DepthOut").Value)
            sTxt = Format(sngStart, "0.0")
            DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         End If
         
         sngCut = sngEnd - sngStart
         DataValueText Format(sngCut, "0.0"), vbTable.Cell(lRow, 5).Range
         
         If Not IsNull(rs.Fields("Comments").Value) Then
            DataValueText rs.Fields("Comments").Value, vbTable.Cell(lRow, 6).Range
         Else
            DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         
         rs.MoveNext
         lRow = lRow + 1
      Loop
      
      'Border the data
      vbRange.Start = vbTable.Rows(5).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
End Sub


Public Sub CoringSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim cu As Geol_UOM.UOM
Dim sTxt As String
'Dim sCurrWRAuto As String
'Dim lRowData As Long
Dim sngRecovery As Single
Dim sngCut As Single
Dim sngEnd As Single
Dim sngStart As Single


   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set cu = New Geol_UOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load
      
      Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      Set vbTable = Nothing
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      SectionHeaderText CHDR_CORINGSUMMARY, vbTable.Cell(1, 1).Range, iLevel
      Border vbTable.Cell(1, 1).Range
      
      sSQL = "SELECT Core_Header_Table.Core_Date,Core_Header_Table.Core_Number,Core_Header_Table.Start_Depth, "
      sSQL = sSQL & " Core_Header_Table.End_Depth,Core_Header_Table.Recovery_Length,Core_Header_Table.Comments, "
      sSQL = sSQL & " tblSideTrack.WellID,tblSideTrack.WellType "
      sSQL = sSQL & " FROM Core_Header_Table Core_Header_Table INNER JOIN tblSideTrack tblSideTrack ON"
      sSQL = sSQL & "   Core_Header_Table.HoleId = tblSideTrack.HoleId"
      'sSQL = sSQL & " WHERE tblSideTrack.WellID=" & SqlGUID(WellID)
      sSQL = sSQL & " WHERE tblSideTrack.HoleID=" & SqlGUID(HoleId)
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 2, 7)
      
      'Border the headers
      vbRange.Start = vbTable.Rows(2).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      DataHeaderText "Date", vbTable.Cell(2, 1).Range
      DataHeaderText "Core #", vbTable.Cell(2, 2).Range
      DataHeaderText "Cored Interval", vbTable.Cell(2, 3).Range
      DataHeaderText "Cut", vbTable.Cell(2, 4).Range
      DataHeaderText "Recovery", vbTable.Cell(2, 5).Range
      DataHeaderText "Recovery", vbTable.Cell(2, 6).Range
      DataHeaderText "Comments", vbTable.Cell(2, 7).Range
      
      DataValueText "", vbTable.Cell(3, 1).Range
      DataValueText "", vbTable.Cell(3, 2).Range
      DataValueText "(" & cu.Label("Core_Header_Table", "Start_Depth") & ")", vbTable.Cell(3, 3).Range
      DataValueText "(" & cu.Label("Core_Header_Table", "Start_Depth") & ")", vbTable.Cell(3, 4).Range
      DataValueText "(" & cu.Label("Core_Header_Table", "Recovery_Length") & ")", vbTable.Cell(3, 5).Range
      DataValueText "(%)", vbTable.Cell(3, 6).Range
      DataValueText "", vbTable.Cell(3, 7).Range
      
      lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 7)
      End If
      Do While Not rs.EOF
         Set vbRange = vbTable.Range
         vbRange.Start = vbRange.End
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 7)
         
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
      
      'Border the data
      vbRange.Start = vbTable.Rows(4).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      Border vbRange
      
      
End Sub


Public Sub GeologicalSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler
   

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTable = Nothing
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   SectionHeaderText CHDR_GEOLOGICAL_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
   Border vbTable.Cell(1, 1).Range
   
   InsertEndOfSection vbSection, vbCrLf
   
   sSQL = "SELECT Geological_Summary "
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("Geological_Summary").Value) Then
            'DataValueText rsWell.Fields("Geological_Summary").Value, vbTable.Cell(2, 1).Range
            mdiGeois.rtfText.TextRTF = rs.Fields("Geological_Summary").Value
            mdiGeois.rtfText.SaveFile App.Path & "\RWSumm.rtf", rtfRTF
            'vbTable.Cell(2, 1).Range.InsertFile App.Path & "\RWSumm.rtf"
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
            vbRange.InsertFile App.Path & "\RWSumm.rtf"
            Kill App.Path & "\RWSumm.rtf"
         Else
         '         DataValueText "", vbTable.Cell(2, 1).Range
         End If
      End If
   End If

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GeologicalSummary"
   Resume exit_sub
End Sub


Private Sub InsertDocument(ByVal sDocPath As String)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range

   On Error GoTo err_handler

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
'   Border vbTable.Cell(1, 1).Range
   
   'vbRange.InsertFile sDocPath, , True
   InsertEndOfSection vbSection, vbCrLf
   vbRange.Select
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InsertDocument"
   Resume exit_sub

End Sub


Private Sub InsertFigure(ByVal sDocPath As String, ByVal sCaption As String)
Dim vbSection As Word.Section
Dim vbRange As Word.Range
Dim oInlineShape As Word.InlineShape

   On Error GoTo err_handler

   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
'   Set vbTable = Nothing
'   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'   SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
'   Border vbTable.Cell(1, 1).Range
   
   'vbRange.InsertFile sDocPath, , True
   'vbRange.Shapes(0).AddPicture sDocPath, False, False
   'Set oShape = vbdoc.Shapes.AddPicture(sDocPath, LinkToFile:=False, SaveWithDocument:=True)
   'vbRange.ShapeRange
   Set oInlineShape = vbRange.InlineShapes.AddPicture(sDocPath, LinkToFile:=False, SaveWithDocument:=True)
   
   'Set vbRange = vbSection.Range
   'vbRange.Start = vbRange.End
   'vbRange.InsertCaption wdCaptionFigure, Title:=" " & sDocPath, Position:=wdCaptionPositionBelow '"Figure Me"
   oInlineShape.Range.InsertCaption wdCaptionFigure, Title:=" " & sCaption, Position:=wdCaptionPositionBelow
   InsertEndOfSection vbSection, vbCrLf
   vbRange.Select
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InsertFigure"
   Resume exit_sub

End Sub


Private Sub CreateHeading(ByVal sHeading As String, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTable = Nothing
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   SectionHeaderText sHeading, vbTable.Cell(1, 1).Range, iLevel
   Border vbTable.Cell(1, 1).Range
   
   InsertEndOfSection vbSection, vbCrLf
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CreateHeading"
   Resume exit_sub
End Sub


Public Sub DrillingSummary(vbdoc As Word.Document, Optional ByVal iLevel As Long = 1)
Dim vbSection As Word.Section
Dim vbTable As Word.Table
Dim vbRange As Word.Range
Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler
   

   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTable = Nothing
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   SectionHeaderText CHDR_OPERATIONS_DRILLING_SUMMARY, vbTable.Cell(1, 1).Range, iLevel
   Border vbTable.Cell(1, 1).Range
   
   InsertEndOfSection vbSection, vbCrLf
   
   sSQL = "SELECT Drilling_Summary "  'Geological_Summary
   sSQL = sSQL & " FROM  Well_Table "
   sSQL = sSQL & " WHERE Seq = " & SqlGUID(WellID)
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("Drilling_Summary").Value) Then
            'DataValueText rsWell.Fields("Drilling_Summary").Value, vbTable.Cell(2, 1).Range
            mdiGeois.rtfText.TextRTF = rs.Fields("Drilling_Summary").Value
            mdiGeois.rtfText.SaveFile App.Path & "\RWSumm.rtf", rtfRTF
            'vbTable.Cell(2, 1).Range.InsertFile App.Path & "\RWSumm.rtf"
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
            vbRange.InsertFile App.Path & "\RWSumm.rtf"
            Kill App.Path & "\RWSumm.rtf"
         Else
         '         DataValueText "", vbTable.Cell(2, 1).Range
         End If
      End If
   End If

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DrillingSummary"
   Resume exit_sub
End Sub


Private Sub SetUpDocumentStyles()
Dim vbStyle As Word.Style
Dim lVar As Long

   'Set up font styles
   '===================
   
   For lVar = 1 To 9
      Set vbStyle = vbdoc.Styles.Add("RWEB_SectionHeader" & Format(lVar, "00"))
      vbStyle.Font.Name = "Arial"
      vbStyle.Font.Color = wdColorWhite
      vbStyle.Font.Bold = True
      vbStyle.Font.Size = 9
      'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
      vbStyle.ParagraphFormat.SpaceBefore = 1
      vbStyle.ParagraphFormat.SpaceAfter = 1
   Next
   
'prgReport.Value = 1
ShowProgress 1, "Font Styles - Section Headers"
   
   For lVar = 1 To 9
      Set vbStyle = vbdoc.Styles.Add("RWEB_FigureHeader" & Format(lVar, "00"))
      vbStyle.Font.Name = "Arial"
      vbStyle.Font.Color = wdColorWhite
      vbStyle.Font.Bold = True
      vbStyle.Font.Size = 9
      'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
      vbStyle.ParagraphFormat.SpaceBefore = 1
      vbStyle.ParagraphFormat.SpaceAfter = 1
   Next
   
'prgReport.Value = 2
ShowProgress 1, "Font Styles - Figure Headers"

   Set vbStyle = vbdoc.Styles.Add("RWEB_TableHeader")
   vbStyle.Font.Name = "Arial"
   vbStyle.Font.Color = wdColorWhite
   vbStyle.Font.Bold = True
   vbStyle.Font.Size = 9
   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
   vbStyle.ParagraphFormat.SpaceBefore = 1
   vbStyle.ParagraphFormat.SpaceAfter = 1
      
'prgReport.Value = 3
ShowProgress 1, "Font Styles - Table Headers"

   Set vbStyle = vbdoc.Styles.Add("RWEB_DataHeader")
   vbStyle.Font.Name = "Arial"
   'vbStyle.Font.Color = wdColorWhite
   vbStyle.Font.Bold = True
   vbStyle.Font.Size = 9
   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
   vbStyle.ParagraphFormat.SpaceBefore = 1
   vbStyle.ParagraphFormat.SpaceAfter = 1
      
'prgReport.Value = 4
ShowProgress 1, "Font Styles - Data Headers"

   Set vbStyle = vbdoc.Styles.Add("RWEB_DataValue")
   vbStyle.Font.Name = "Arial"
   'vbStyle.Font.Color = wdColorWhite
   vbStyle.Font.Bold = False
   vbStyle.Font.Size = 9
   'vbStyle.Shading.BackgroundPatternColorIndex = wdTeal
   vbStyle.ParagraphFormat.SpaceBefore = 1
   vbStyle.ParagraphFormat.SpaceAfter = 1
      
'prgReport.Value = 5
ShowProgress 1, "Font Styles - Data Values"

      
End Sub

'Public Sub MoveEndOfSection(oSection As Word.Section)'
'
'End Sub

Public Sub InsertEndOfSection(oSection As Word.Section, sTxt As String)
   'Set vbRange = vbSection.Range
   'vbRange.Start = vbRange.End
   With oSection.Range
      .Start = .End
      .InsertAfter vbCrLf
   End With
End Sub


Public Sub SectionHeader(SectionRange As Word.Range, Optional iLevel As Long = 1)
         
   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   With SectionRange
      .Style = "RWEB_SectionHeader" & Format(iLevel, "00")
'      .Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = True
'      .Font.Size = 9
'      .Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub

Public Sub SectionHeaderText(sText As String, SectionRange As Word.Range, Optional iLevel As Long = 1)
Dim vbStyle As Word.Style
   
         
   If iLevel < 1 Then iLevel = 1
   If iLevel > 10 Then iLevel = 10
   
   With SectionRange
      .Style = "RWEB_SectionHeader" & Format(iLevel, "00")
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
      .Shading.BackgroundPatternColorIndex = wdTeal 'vbStyle.Shading.BackgroundPatternColorIndex
   End With
End Sub


Public Sub TableHeaderText(sText As String, oRange As Word.Range)
Dim vbStyle As Word.Style
   
   With oRange
      .Style = "RWEB_TableHeader"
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
      .Shading.BackgroundPatternColorIndex = wdTeal ' vbStyle.Shading.BackgroundPatternColorIndex
   End With
End Sub


Public Sub Border(oRange As Word.Range)
   With oRange
      .Borders(wdBorderTop).Visible = True
      .Borders(wdBorderBottom).Visible = True
      .Borders(wdBorderLeft).Visible = True
      .Borders(wdBorderRight).Visible = True
      
   End With
End Sub

Public Sub DataHeader(SectionRange As Word.Range)
      
   With SectionRange
      .Style = "RWEB_DataHeader"
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = True
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub


Public Sub DataHeaderText(sText As String, SectionRange As Word.Range)
      
   With SectionRange
      .Style = "RWEB_DataHeader"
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


Public Sub DataValue(SectionRange As Word.Range)
      
   With SectionRange
      .Style = "RWEB_DataValue"
'      '.Font.Color = wdColorWhite
'      .Font.Name = "Arial"
'      .Font.Bold = False
'      .Font.Size = 9
'      '.Shading.BackgroundPatternColorIndex = wdTeal
   End With
End Sub

Public Sub DataValueText(sText As String, SectionRange As Word.Range)
      
   With SectionRange
      .Style = "RWEB_DataValue"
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


Private Function GetElipsoid(ByVal EllipsoidID As String) As String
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
   rsTemp.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
   LogError Err.Number, Err.Description, Me.Name & ".GetEllipsoid" 'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Private Function GetDatum(ByVal DatumID As String) As String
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
   rsTemp.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
   LogError Err.Number, Err.Description, Me.Name & ".GetDatum"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Private Function GetElevation(ByVal ElevationID As String) As String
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
   rsTemp.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
   LogError Err.Number, Err.Description, Me.Name & ".GetElevation"  'Me.Name & ".GetEllipsoid"
   Resume exit_function
   
End Function


Private Sub Form_Activate()
Static bBeenHere As Boolean

   If bBeenHere Then Exit Sub
   
   bBeenHere = True
   
   GenerateReport

   Unload Me
End Sub

