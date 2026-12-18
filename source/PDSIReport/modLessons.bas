Attribute VB_Name = "modLessons"
Option Explicit

'LESN_Formation
#If EarlyBind Then
   Public Sub LESN_Formation(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
   Dim oInlineShape As Word.InlineShape
#Else
   Public Sub LESN_Formation(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
   Dim oInlineShape As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long, lCol As Long
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim oComp As PDSIReport.CComponent
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sTxt As String
Dim lRowData As Long
Dim cu As PDSIUOM.uom
Dim sngRowWidth As Single

Dim sCurFormation As String
Dim sCurCatName As String, sCurCatMain As String, sCurCatMinor As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LESN_Formation")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   
   sSQL = sSQL & " SELECT Well_Table.Well, LL.LLCatMinorID,LL.LLDate,LL.LLDepth,LL.LLImpactOnOpsID,LL.LLFollowUpRequired,"
   sSQL = sSQL & "    LL.LLCompletionDate,LL.LLProblemDesc,LL.LLImmediateCause,LL.LLRootCause,LL.LLSolutionApplied,"
   sSQL = sSQL & "    LL.LLFollowUpResults,LU_Cat_Minor.CatMinorName,F.Formation_Name,LU_Cat_Main.CatMainName,"
   sSQL = sSQL & "    LU_Cat_Primary.CatName"
   sSQL = sSQL & " FROM ((((((Well_Table INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID)"
   sSQL = sSQL & "    INNER JOIN Lessons_Learnt LL ON tblSideTrack.HoleID = LL.LLHoleID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Minor ON LL.LLCatMinorID = LU_Cat_Minor.CatMinorID)"
   sSQL = sSQL & "    RIGHT OUTER JOIN Well_Formation_Tops_Table WFT ON LL.LLFTAuto = WFT.FTAuto)"
   sSQL = sSQL & "    INNER JOIN LU_Formations F ON WFT.FormationID = F.FormationID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Main ON LU_Cat_Minor.CatMainID = LU_Cat_Main.CatMainID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Primary ON LU_Cat_Main.CatID = LU_Cat_Primary.CatID"
   sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlChar(g_WellID)
   sSQL = sSQL & " ORDER BY F.Formation_Name ASC, LU_Cat_Primary.CatName ASC,"
   sSQL = sSQL & "    LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC"
   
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
   
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgCritical").Picture, App.Path & "\imgCritical.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgSerious").Picture, App.Path & "\imgSerious.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgMinor").Picture, App.Path & "\imgMinor.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgSuggest").Picture, App.Path & "\imgSuggest.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgCross").Picture, App.Path & "\imgCross.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgTick").Picture, App.Path & "\imgTick.bmp"
   
   ReleaseObject vbTable
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   lRow = 0
   lRowData = 1
   
   If Not (vbTable Is Nothing) Then
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
   End If
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   lRow = lRow + 1
   vbTable.Cell(lRow, 1).Width = sngSectionWidth
   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range, 8
   Set vbRange = vbTable.Cell(lRow, 1).Range
   
         Set vbRange = vbTable.Cell(lRow, 1).Range
         
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgTick.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Follow up completed     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCross.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Follow up required     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCritical.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Critical     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSerious.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Serious     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgMinor.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Minor     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSuggest.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Suggestion"
   
   
   
   vbTable.Rows.Add
   lRow = lRow + 1
   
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
   
   lRow = 3
   frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Status", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Well Name", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Depth", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Problem Description", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Immediate Cause", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Root Cause", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Solution Applied", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Follow up Results", vbTable.Cell(lRow, 10).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   
   'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   For lCol = 2 To 10
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label("Lessons_Learnt", "LLDepth") & ")"
   'vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "DataRate") & ")"
   'vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "DataDensity") & ")"
   
   sCurFormation = ""
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 10
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            If lCol < 6 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            Else
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 6
            End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            If lCol = 3 Or lCol = 4 Or lCol = 5 Then
               vbTable.Cell(lRow, lCol).RightPadding = 0
            End If
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      End If
      
      If sCurFormation <> rs.Fields("Formation_Name").Value Then
         
         'Status Key
'         If sCurFormation <> "" Then
'            vbTable.Rows.Add
'            lRow = lRow + 1
'            'Set oRow = vbTable.Rows(lRow - 1)
'            vbTable.Cell(lRow - 1, 2).Merge (vbTable.Cell(lRow - 1, 10))
'
'            sTxt = "Follow up completed"
'            sTxt = sTxt & vbTab & "Follow up required"
'            sTxt = sTxt & vbTab & "Critical"
'            sTxt = sTxt & vbTab & "Serious"
'            sTxt = sTxt & vbTab & "Minor"
'            sTxt = sTxt & vbTab & "Suggestion"
'            frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow - 1, 2).Range
'
'            vbTable.Rows.Add
'            lRow = lRow + 1
'         End If
         
         sCurFormation = rs.Fields("Formation_Name").Value
         sCurCatName = "": sCurCatMain = "": sCurCatMinor = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurFormation, vbTable.Cell(lRow - 1, 1).Range
         vbTable.Cell(lRow - 1, 1).LeftPadding = vbWord.CentimetersToPoints(0.05)
      End If
      
      If sCurCatName <> rs.Fields("CatName").Value Then
         sCurCatName = rs.Fields("CatName").Value
         sCurCatMain = "": sCurCatMinor = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatName, vbTable.Cell(lRow - 1, 1).Range
         vbTable.Cell(lRow - 1, 1).LeftPadding = vbWord.CentimetersToPoints(0.25)
      End If
      
      If sCurCatMain <> rs.Fields("CatMainName").Value Then
         sCurCatMain = rs.Fields("CatMainName").Value
         sCurCatMinor = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatMain, vbTable.Cell(lRow - 1, 1).Range
         vbTable.Cell(lRow - 1, 1).LeftPadding = vbWord.CentimetersToPoints(0.45)
      End If
      
      If sCurCatMinor <> rs.Fields("CatMinorName").Value Then
         sCurCatMinor = rs.Fields("CatMinorName").Value
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatMinor, vbTable.Cell(lRow - 1, 1).Range
         vbTable.Cell(lRow - 1, 1).LeftPadding = vbWord.CentimetersToPoints(0.65)
      End If
      
      Set oRow = vbTable.Rows(lRow)

      Set vbRange = vbTable.Cell(lRow, 2).Range
      
      If Not IsNull(rs.Fields("LLFollowUpRequired").Value) Then
         If rs.Fields("LLFollowUpRequired").Value <> 0 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCross.bmp", LinkToFile:=False, SaveWithDocument:=True)
         Else
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgTick.bmp", LinkToFile:=False, SaveWithDocument:=True)
         End If
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
      End If
      
      If Not IsNull(rs.Fields("LLImpactOnOpsID").Value) Then
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " "
         vbRange.Start = vbRange.End - 1
         If rs.Fields("LLImpactOnOpsID").Value = 0 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCritical.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 1 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSerious.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 2 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgMinor.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 3 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSuggest.bmp", LinkToFile:=False, SaveWithDocument:=True)
         End If
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
      End If
      
      If Not IsNull(rs.Fields("Well").Value) Then
         sTxt = rs.Fields("Well").Value
         oRow.Cells(3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLDate").Value) Then
         sTxt = Format$(rs.Fields("LLDate").Value, "dd-Mmm-yyyy")
         oRow.Cells(4).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLDepth").Value) Then
         sTxt = Format(cu.getX("Lessons_Learnt", "LLDepth", rs.Fields("LLDepth").Value), "0.0")
         oRow.Cells(5).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLProblemDesc").Value) Then
         sTxt = rs.Fields("LLProblemDesc").Value
         oRow.Cells(6).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLImmediateCause").Value) Then
         sTxt = rs.Fields("LLImmediateCause").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLRootCause").Value) Then
         sTxt = rs.Fields("LLRootCause").Value
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLSolutionApplied").Value) Then
         sTxt = rs.Fields("LLSolutionApplied").Value
         oRow.Cells(9).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLFollowUpResults").Value) Then
         sTxt = rs.Fields("LLFollowUpResults").Value
         oRow.Cells(10).Range.Text = sTxt
      End If
   
   
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      
'      'Status Key
'      vbTable.Rows.Add
'      lRow = lRow + 1
'      'Set oRow = vbTable.Rows(lRow - 1)
'      vbTable.Cell(lRow, 2).Merge (vbTable.Cell(lRow, 10))
'
'      sTxt = "Follow up completed"
'      sTxt = sTxt & vbTab & "Follow up required"
'      sTxt = sTxt & vbTab & "Critical"
'      sTxt = sTxt & vbTab & "Serious"
'      sTxt = sTxt & vbTab & "Minor"
'      sTxt = sTxt & vbTab & "Suggestion"
'      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
      
      'vbTable.Rows.Add
      'lRow = lRow + 1
   
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
   
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
   
      vbTable.Rows(lRowData - 4).HeadingFormat = True
      vbTable.Rows(lRowData - 3).HeadingFormat = True
      vbTable.Rows(lRowData - 2).HeadingFormat = True
      vbTable.Rows(lRowData - 1).HeadingFormat = True
   Else
      vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
   End If
   
   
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


#If EarlyBind Then
   Public Sub LESN_Category(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
   Dim oInlineShape As Word.InlineShape
#Else
   Public Sub LESN_Category(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
   Dim oInlineShape As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long, lCol As Long
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim oComp As PDSIReport.CComponent
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sTxt As String
Dim lRowData As Long
Dim cu As PDSIUOM.uom
Dim sngRowWidth As Single

Dim sCurFormation As String
Dim sCurCatName As String, sCurCatMain As String, sCurCatMinor As String
Dim sngLeftPad As Single

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LESN_Category")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   
   sSQL = sSQL & " SELECT Well_Table.Well,tblSideTrack.WellType,"
   sSQL = sSQL & "    LL.LLCatMinorID, LL.LLDate, LL.LLDepth, LL.LLImpactOnOpsID, LL.LLFollowUpRequired,"
   sSQL = sSQL & "    LL.LLCompletionDate, LL.LLProblemDesc, LL.LLImmediateCause, LL.LLRootCause, LL.LLSolutionApplied,"
   sSQL = sSQL & "    LL.LLFollowUpResults, LU_Cat_Minor.CatMinorName, LU_Cat_Main.CatMainName, LU_Cat_Primary.CatName"
   sSQL = sSQL & " FROM  ((((Well_Table INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID)"
   sSQL = sSQL & "    INNER JOIN Lessons_Learnt LL ON tblSideTrack.HoleID = LL.LLHoleID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Minor ON LL.LLCatMinorID = LU_Cat_Minor.CatMinorID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Main ON LU_Cat_Minor.CatMainID = LU_Cat_Main.CatMainID)"
   sSQL = sSQL & "    INNER JOIN LU_Cat_Primary ON LU_Cat_Main.CatID = LU_Cat_Primary.CatID"
   sSQL = sSQL & " WHERE Well_Table.Seq = " & SqlChar(g_WellID)
   sSQL = sSQL & " ORDER BY Well ASC ,WellType ASC, LU_Cat_Primary.CatName ASC,"
   sSQL = sSQL & "    LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC"
   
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
   
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgCritical").Picture, App.Path & "\imgCritical.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgSerious").Picture, App.Path & "\imgSerious.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgMinor").Picture, App.Path & "\imgMinor.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgSuggest").Picture, App.Path & "\imgSuggest.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgCross").Picture, App.Path & "\imgCross.bmp"
   SavePicture frmReportGenerate.imlLessonFlag.ListImages("imgTick").Picture, App.Path & "\imgTick.bmp"
   
   ReleaseObject vbTable
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   lRow = 0
   lRowData = 1
   
   
'   'For Each oLayer In oRptObject.CLayers
'   Set oLayer = oRptObject.CLayers(1)
'   For lvar = 1 To 7
'      If Not (vbTable Is Nothing) Then
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
'      End If
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)
'      lRow = lRow + 1
'
'      lCol = 0
'      sngRowWidth = 0
'      For Each oComp In oLayer.CComponents
'         lCol = lCol + 1
'         If lCol <> oLayer.CComponents.Count Then
'            vbTable.Cell(lRow, lCol).Width = sngSectionWidth * (oComp.WidthPct / 100)
'            sngRowWidth = sngRowWidth + vbTable.Cell(lRow, lCol).Width
'         Else
'            vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
'         End If
'      Next
'   Next
'
'   lRow = 1
'   'frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 1).Range
'   frmReportGenerate.DataHeaderText "Problem Date", vbTable.Cell(lRow, 2).Range
'   frmReportGenerate.DataHeaderText "Problem Depth", vbTable.Cell(lRow + 1, 2).Range
'   frmReportGenerate.DataHeaderText "Problem Description", vbTable.Cell(lRow + 2, 2).Range
'   frmReportGenerate.DataHeaderText "Immediate Cause", vbTable.Cell(lRow + 3, 2).Range
'   frmReportGenerate.DataHeaderText "Root Cause", vbTable.Cell(lRow + 4, 2).Range
'   frmReportGenerate.DataHeaderText "Solution Applied", vbTable.Cell(lRow + 5, 2).Range
'   frmReportGenerate.DataHeaderText "Follow up Results", vbTable.Cell(lRow + 6, 2).Range
'
'   'vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'
'   'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'   For lvar = 0 To 6
'      vbTable.Cell(lRow + lvar, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
'      vbTable.Cell(lRow + lvar, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'   Next

'   vbTable.Rows.Add
'   lRow = lRow + 1
   
'   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label("Lessons_Learnt", "LLDepth") & ")"
   'vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "DataRate") & ")"
   'vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "DataDensity") & ")"
   
   sCurFormation = ""
   
   lRowData = 0
   Do While Not rs.EOF
      
      
'      vbTable.Rows.Add
'      lRow = lRow + 1
'
'      If lRowData = 0 Then
'         lRowData = lRow
'
'         For lCol = 1 To 10
'            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
'            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
'            If lCol < 6 Then
'               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
'            Else
'               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 6
'            End If
'            If lCol <> 1 Then
'               vbTable.Cell(lRow, lCol).LeftPadding = 0
'            End If
'            If lCol = 3 Or lCol = 4 Or lCol = 5 Then
'               vbTable.Cell(lRow, lCol).RightPadding = 0
'            End If
'         Next
'
'         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'         'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'         vbTable.Cell(lRow, 4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
'         vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
'      End If
      
      'Header (Status)
      If sCurFormation = "" Then
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
         'vbTable.Rows.Add
         lRow = lRow + 1
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         sngLeftPad = vbTable.Cell(lRow, 1).LeftPadding '= sngLeftPad + vbWord.CentimetersToPoints(0.6)
         'Set oRow = vbTable.Rows(lRow - 1)
         'vbTable.Cell(lRow - 1, 2).Merge (vbTable.Cell(lRow - 1, 10))
         
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range, 8
         Set vbRange = vbTable.Cell(lRow, 1).Range
         
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgTick.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Follow up completed     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCross.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Follow up required     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCritical.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Critical     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSerious.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Serious     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgMinor.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Minor     "
         
         vbRange.Start = vbRange.End - 1
         Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSuggest.bmp", LinkToFile:=False, SaveWithDocument:=True)
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " Suggestion"
         'sTxt = "Follow up completed"
         'sTxt = sTxt & vbTab & "Follow up required"
         'sTxt = sTxt & vbTab & "Critical"
         'sTxt = sTxt & vbTab & "Serious"
         'sTxt = sTxt & vbTab & "Minor"
         'sTxt = sTxt & vbTab & "Suggestion"
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range, 8
      End If
      'Else
         vbTable.Rows.Add
         lRow = lRow + 1
      'End If
      
      If sCurFormation <> rs.Fields("Well").Value Then
         
         sCurFormation = rs.Fields("Well").Value
         sCurCatName = "": sCurCatMain = "": sCurCatMinor = ""
         
         'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1) ', oLayer.CComponents.Count)
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurFormation, vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         vbTable.Cell(lRow, 1).LeftPadding = sngLeftPad 'vbWord.CentimetersToPoints(0.05)
      End If
      
      If sCurCatName <> rs.Fields("CatName").Value Then
         sCurCatName = rs.Fields("CatName").Value
         sCurCatMain = "": sCurCatMinor = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatName, vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         vbTable.Cell(lRow, 1).LeftPadding = sngLeftPad + vbWord.CentimetersToPoints(0.2)
      End If
      
      If sCurCatMain <> rs.Fields("CatMainName").Value Then
         sCurCatMain = rs.Fields("CatMainName").Value
         sCurCatMinor = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatMain, vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         vbTable.Cell(lRow, 1).LeftPadding = sngLeftPad + vbWord.CentimetersToPoints(0.4)
      End If
      
      If sCurCatMinor <> rs.Fields("CatMinorName").Value Then
         sCurCatMinor = rs.Fields("CatMinorName").Value
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells.Merge
         frmReportGenerate.DataHeaderText sCurCatMinor, vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Width = sngSectionWidth
         vbTable.Cell(lRow, 1).LeftPadding = sngLeftPad + vbWord.CentimetersToPoints(0.6)
      End If
      
      'For Each oLayer In oRptObject.CLayers
      Set oLayer = oRptObject.CLayers(1)
      'For lvar = 1 To 7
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
      
      frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
      
      vbTable.Cell(lRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
      vbTable.Cell(lRow, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      
      For lvar = 2 To 7
         vbTable.Rows.Add
         lRow = lRow + 1
      Next
      
      lRow = lRow - 6
      'frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 1).Range
'      frmReportGenerate.DataHeaderText "Problem Date", vbTable.Cell(lRow, 2).Range
'      frmReportGenerate.DataHeaderText "Problem Depth", vbTable.Cell(lRow + 1, 2).Range
'      frmReportGenerate.DataHeaderText "Problem Description", vbTable.Cell(lRow + 2, 2).Range
'      frmReportGenerate.DataHeaderText "Immediate Cause", vbTable.Cell(lRow + 3, 2).Range
'      frmReportGenerate.DataHeaderText "Root Cause", vbTable.Cell(lRow + 4, 2).Range
'      frmReportGenerate.DataHeaderText "Solution Applied", vbTable.Cell(lRow + 5, 2).Range
'      frmReportGenerate.DataHeaderText "Follow up Results", vbTable.Cell(lRow + 6, 2).Range

   
      Set vbRange = vbTable.Cell(lRow, 1).Range
      
      If Not IsNull(rs.Fields("LLFollowUpRequired").Value) Then
         If rs.Fields("LLFollowUpRequired").Value <> 0 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCross.bmp", LinkToFile:=False, SaveWithDocument:=True)
         Else
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgTick.bmp", LinkToFile:=False, SaveWithDocument:=True)
         End If
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
      End If
      
      If Not IsNull(rs.Fields("LLImpactOnOpsID").Value) Then
         vbRange.Start = vbRange.End - 1
         vbRange.Text = " "
         vbRange.Start = vbRange.End - 1
         If rs.Fields("LLImpactOnOpsID").Value = 0 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgCritical.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 1 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSerious.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 2 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgMinor.bmp", LinkToFile:=False, SaveWithDocument:=True)
         ElseIf rs.Fields("LLImpactOnOpsID").Value = 3 Then
            Set oInlineShape = vbRange.InlineShapes.AddPicture(App.Path & "\imgSuggest.bmp", LinkToFile:=False, SaveWithDocument:=True)
         End If
         oInlineShape.ScaleHeight = 40
         oInlineShape.ScaleWidth = 40
      End If
   
      vbTable.Cell(lRow, 2).Range.Text = "Problem Date"
      vbTable.Cell(lRow + 1, 2).Range.Text = "Problem Depth"
      vbTable.Cell(lRow + 2, 2).Range.Text = "Problem Description"
      vbTable.Cell(lRow + 3, 2).Range.Text = "Immediate Cause"
      vbTable.Cell(lRow + 4, 2).Range.Text = "Root Cause"
      vbTable.Cell(lRow + 5, 2).Range.Text = "Solution Applied"
      vbTable.Cell(lRow + 6, 2).Range.Text = "Follow up Results"
      
      'vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      
      'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'      For lvar = 0 To 6
'         vbTable.Cell(lRow + lvar, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
'         vbTable.Cell(lRow + lvar, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
'      Next
      
'      Set oRow = vbTable.Rows(lRow)

'      If Not IsNull(rs.Fields("Well").Value) Then
'         sTxt = rs.Fields("Well").Value
'         oRow.Cells(3).Range.Text = sTxt
'      End If

      If Not IsNull(rs.Fields("LLDate").Value) Then
         sTxt = Format$(rs.Fields("LLDate").Value, "dd-Mmm-yyyy")
         'oRow.Cells(4).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 3).Range
         vbTable.Cell(lRow, 3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLDepth").Value) Then
         sTxt = Format(cu.getX("Lessons_Learnt", "LLDepth", rs.Fields("LLDepth").Value), "0.0") & " (" & cu.Label & ")"
         'oRow.Cells(5).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 1, 3).Range
         vbTable.Cell(lRow + 1, 3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLProblemDesc").Value) Then
         sTxt = rs.Fields("LLProblemDesc").Value
         'oRow.Cells(6).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 2, 3).Range
         vbTable.Cell(lRow + 2, 3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("LLImmediateCause").Value) Then
         sTxt = rs.Fields("LLImmediateCause").Value
         'oRow.Cells(7).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 3, 3).Range
         vbTable.Cell(lRow + 3, 3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLRootCause").Value) Then
         sTxt = rs.Fields("LLRootCause").Value
         'oRow.Cells(8).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 4, 3).Range
         vbTable.Cell(lRow + 4, 3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLSolutionApplied").Value) Then
         sTxt = rs.Fields("LLSolutionApplied").Value
         'oRow.Cells(9).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 5, 3).Range
         vbTable.Cell(lRow + 5, 3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LLFollowUpResults").Value) Then
         sTxt = rs.Fields("LLFollowUpResults").Value
         'oRow.Cells(10).Range.Text = sTxt
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 6, 3).Range
         vbTable.Cell(lRow + 6, 3).Range.Text = sTxt
      End If
   
      lRow = lRow + 6
      
      rs.MoveNext
      
      DoEvents
   Loop
   
   'Border the Header
   If lRow <> 0 Then
      
      'Status Key
'      vbTable.Rows.Add
'      lRow = lRow + 1
'      'Set oRow = vbTable.Rows(lRow - 1)
'      vbTable.Cell(lRow, 2).Merge (vbTable.Cell(lRow, 10))
'
'      sTxt = "Follow up completed"
'      sTxt = sTxt & vbTab & "Follow up required"
'      sTxt = sTxt & vbTab & "Critical"
'      sTxt = sTxt & vbTab & "Serious"
'      sTxt = sTxt & vbTab & "Minor"
'      sTxt = sTxt & vbTab & "Suggestion"
'      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
      
      'vbTable.Rows.Add
      'lRow = lRow + 1
   
'      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
'      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
'      frmReportGenerate.Border vbRange
'
'      'Border the data
'      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
'      vbRange.End = vbTable.Range.End
'      frmReportGenerate.Border vbRange
   
      vbTable.Rows(1).HeadingFormat = True
      vbTable.Rows(2).HeadingFormat = True
   
      If lRow > 3 Then
         vbRange.Start = vbTable.Rows(3).Cells(1).Range.Start
         vbRange.End = vbTable.Range.End
         frmReportGenerate.Border vbRange
      End If
   End If
   
   
exit_sub:
   ReleaseObject oInlineShape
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

