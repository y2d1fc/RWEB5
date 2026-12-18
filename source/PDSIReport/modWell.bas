Attribute VB_Name = "modWell"
Option Explicit


#If EarlyBind Then
   Public Sub WELL_Diary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_Diary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sTxt As String
Dim lRowData As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_Diary")
   
   sSQL = " SELECT Dates,Event_Time,Event_Description"
   sSQL = sSQL & " FROM Well_Diary_Table"
   sSQL = sSQL & " WHERE WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " ORDER BY Dates,Event_Time"
      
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
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      'Set vbRange = vbTable.Range
      'vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
      lRow = 1 'lRow + 1
      
      Set oLayer = oRptObject.CLayers(1)
      
      With vbTable.Rows(lRow)
         .Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         .Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         .Cells(3).Width = sngSectionWidth - .Cells(1).Width - .Cells(2).Width
               
         With .Cells(1).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
         With .Cells(2).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
      End With
      
'      vbTable.Cell(lRow, 1).Select
'      vbWord.selection.InsertRowsBelow 1
      
      'Border the header
      'vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
      'vbRange.End = vbTable.Range.End
      'Border vbRange
      
      frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "Event Time", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataHeaderText "Event Description", vbTable.Cell(lRow, 3).Range
      
      Set vbRange = vbTable.Rows(lRow).Range
      vbRange.End = vbTable.Rows(lRow).Range.End
      'vbRange.Paragraphs.SpaceAfter = 4 '4 points
      'vbRange.ParagraphFormat.SpaceAfter = 4
      vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
      
      lRow = lRow + 1
      lRowData = lRow
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
         'vbTable.Cell(lRow - 1, 1).Select
         'vbWord.Selection.InsertRowsBelow 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         Set oRow = vbTable.Rows.Add '(oRow)
         
         frmReportGenerate.DataValueText "", oRow.Cells(1).Range
         oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         frmReportGenerate.DataValueText "", oRow.Cells(2).Range
         oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         frmReportGenerate.DataValueText "", oRow.Cells(3).Range
         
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

         'vbTable.cell(lRow - 1, 1).Select
         'vbWord.selection.InsertRowsBelow (1)
         vbTable.Rows.Add
      End If
      
      Do While Not rs.EOF
      
         'vbWord.selection.insertrowsbelow rs.RecordCount
         'Set vbRange = vbTable.Range
         'vbRange.Start = vbRange.End
         If lRow <> lRowData Then
            Set oRow = vbTable.Rows.Add '(oRow)
         End If
         'Set oRow = vbTable.Rows(lRow)
        
         With oRow
         
            sTxt = ""
            If Not IsNull(rs.Fields("Dates").Value) Then
               sTxt = Format(rs.Fields("Dates").Value, "dd-Mmm-yyyy")
               .Cells(1).Range.Text = sTxt
            End If
               
            sTxt = ""
            If Not IsNull(rs.Fields("Event_Time").Value) Then
               sTxt = Format(rs.Fields("Event_Time").Value, "Hh:nn")
               .Cells(2).Range.Text = sTxt
            End If
               
            sTxt = ""
            If Not IsNull(rs.Fields("Event_Description").Value) Then
               sTxt = rs.Fields("Event_Description").Value
               .Cells(3).Range.Text = sTxt
            End If
               
         End With
         
         rs.MoveNext
         lRow = lRow + 1
         
         DoEvents
      Loop
      
'      If bUserPressedCancel Then
'         GoTo exit_sub
'      End If
      
      'Border the Header
      vbRange.Start = vbTable.Rows(lRowData - 1).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      'vbRange.Select
      'vbTable.Rows(lRowData - 2).HeadingFormat = True
      vbTable.Rows(lRowData - 1).HeadingFormat = True
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
exit_sub:
   ReleaseObject vbTable
   ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject rs
   'ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub



#If EarlyBind Then
   Public Sub WELL_DailyOperations(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_DailyOperations(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
#End If
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lRow As Long
Dim lvar As Long
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim oLayer As CLayer
Dim sTxt As String
Dim lRowData As Long
Dim cu As PDSIUOM.uom
Dim sUnitTbl As String
Dim sUnitFld As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_Operations")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = " SELECT ST.WellType,MR.Report_Date, MR.Report_Number,MR.Midnight_Depth, MR.H24_Summary "
   sSQL = sSQL & " FROM tblSideTrack ST,Morning_Report_Table MR "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " ORDER BY MR.Report_Date"
      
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
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      'Set vbRange = vbTable.Range
      'vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 5)
      lRow = 1 'lRow + 1
      
      Set oLayer = oRptObject.CLayers(1)
      
      With vbTable.Rows(lRow)
         .Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
         .Cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
         .Cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
         .Cells(4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
         .Cells(5).Width = sngSectionWidth - .Cells(1).Width - .Cells(2).Width - .Cells(3).Width - .Cells(4).Width
               
         With .Cells(1).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         
         With .Cells(2).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         .Cells(2).LeftPadding = 0
         .Cells(2).RightPadding = 0
         
         With .Cells(3).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         .Cells(3).LeftPadding = 0
         .Cells(3).RightPadding = 0
         
         With .Cells(4).Borders(wdBorderRight)
            .Visible = True
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
         End With
         .Cells(4).LeftPadding = 0
         .Cells(4).RightPadding = 0
               'For lCol = 2 To lCols - 1
               '   With .cell(lRowData, lCol)
               '      .LeftPadding = 0
               '      .RightPadding = 0
               '      .Borders(wdBorderRight).Visible = True
               '   End With
               'Next lCol
      
      End With
      
      'vbTable.cell(lRow, 1).Select
      'vbWord.selection.InsertRowsBelow 1
      vbTable.Rows.Add
      
      'Border the header
      'vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
      'vbRange.End = vbTable.Range.End
      'Border vbRange
      
      frmReportGenerate.DataHeaderText "Well ID", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "Report Date", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataHeaderText "Report #", vbTable.Cell(lRow, 3).Range
      frmReportGenerate.DataHeaderText "Midnight Depth", vbTable.Cell(lRow, 4).Range
      frmReportGenerate.DataHeaderText "24 Hour Summary", vbTable.Cell(lRow, 5).Range
      
   sUnitTbl = "Morning_Report_Table"
   sUnitFld = "Midnight_Depth"
   
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 2).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 3).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, sUnitFld) & ")", vbTable.Cell(lRow + 1, 4).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 5).Range
      
      Set vbRange = vbTable.Rows(lRow).Range
      vbRange.End = vbTable.Rows(lRow + 1).Range.End
      'vbRange.Paragraphs.SpaceAfter = 4 '4 points
      'vbRange.ParagraphFormat.SpaceAfter = 4
      vbRange.ParagraphFormat.Alignment = wdAlignParagraphCenter
      
      lRow = lRow + 2
      lRowData = lRow
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
         'vbTable.Cell(lRow - 1, 1).Select
         'vbWord.Selection.InsertRowsBelow 1
         
         Set oRow = vbTable.Rows(lRow - 1)
         Set oRow = vbTable.Rows.Add '(oRow)
         
         frmReportGenerate.DataValueText "", oRow.Cells(1).Range
         oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         frmReportGenerate.DataValueText "", oRow.Cells(2).Range
         oRow.Cells(2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         frmReportGenerate.DataValueText "", oRow.Cells(3).Range
         oRow.Cells(3).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         frmReportGenerate.DataValueText "", oRow.Cells(4).Range
         oRow.Cells(4).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         frmReportGenerate.DataValueText "", oRow.Cells(5).Range
         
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

         'vbTable.cell(lRow - 1, 1).Select
         'vbWord.selection.InsertRowsBelow (1)
         vbTable.Rows.Add
      End If
      
      Do While Not rs.EOF
      
         'vbWord.selection.insertrowsbelow rs.RecordCount
         'Set vbRange = vbTable.Range
         'vbRange.Start = vbRange.End
         If lRow <> lRowData Then
            Set oRow = vbTable.Rows.Add '(oRow)
         End If
         'Set oRow = vbTable.Rows(lRow)
        
         With oRow
         
            sTxt = ""
            If Not IsNull(rs.Fields("WellType").Value) Then
               sTxt = rs.Fields("WellType").Value
               .Cells(1).Range.Text = sTxt
            End If
               
            sTxt = ""
            If Not IsNull(rs.Fields("Report_Date").Value) Then
               sTxt = Format(rs.Fields("Report_Date").Value, "dd-Mmm-yyyy")
               .Cells(2).Range.Text = sTxt
            End If
               
            sTxt = ""
            If Not IsNull(rs.Fields("Report_Number").Value) Then
               sTxt = rs.Fields("Report_Number").Value
               .Cells(3).Range.Text = sTxt
            End If
               
            'Midnight_Depth
            sTxt = ""
            If Not IsNull(rs.Fields(sUnitFld).Value) Then
               sTxt = Format(cu.getX(sUnitTbl, sUnitFld, rs.Fields(sUnitFld).Value), "0.0")
               .Cells(4).Range.Text = sTxt
            End If
               
            sTxt = ""
            If Not IsNull(rs.Fields("H24_Summary").Value) Then
               sTxt = rs.Fields("H24_Summary").Value
               .Cells(5).Range.Text = sTxt
            End If
               
         End With
         
         rs.MoveNext
         lRow = lRow + 1
         
         DoEvents
      Loop
      
'      If bUserPressedCancel Then
'         GoTo exit_sub
'      End If
      
      'Border the Header
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      'vbRange.Select
      vbTable.Rows(lRowData - 2).HeadingFormat = True
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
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
   Public Sub WELL_GasSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_GasSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double, dTotalGas As Double
Dim sCurGasType As String
Dim sGasType As String
Dim dCTotal As Double
Dim dC1 As Double, dC2 As Double, dC3 As Double, diC4 As Double, dnC4 As Double, diC5 As Double, dnC5 As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_GasSummary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT ST.WellType,Gas_Type,Gas_Top_Depth,Gas_Bottom_Depth,Total_Gas,C1,C2,C3,iC4,nC4,iC5,nC5"
   sSQL = sSQL & " FROM tblSidetrack ST, Morning_Report_Table MR, Gas_Table GT "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " AND GT.MRAuto = MR.MRAuto "
   sSQL = sSQL & " ORDER BY Gas_Type,Gas_Top_Depth"
      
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
   
   sUnitTbl = "Gas_Table"
   
   ReleaseObject vbTable
   sCurGasType = "ZzZzZz"
   
   Do While Not rs.EOF
      sGasType = ""
      dC1 = 0: dC2 = 0: dC3 = 0: diC4 = 0: dnC4 = 0: diC5 = 0: dnC5 = 0: dCTotal = 0
      
      If Not IsNull(rs.Fields("Gas_Type").Value) Then
         sGasType = rs.Fields("Gas_Type").Value
      End If
      If (sGasType <> sCurGasType) Then
         If sCurGasType <> "ZzZzZz" Then
            'Border the Header
            vbRange.Start = vbTable.Rows(lRowData - 3).Cells(1).Range.Start
            vbRange.End = vbTable.Rows(lRowData - 3).Range.End
            frmReportGenerate.Border vbRange
            
            vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
            vbRange.End = vbTable.Rows(lRowData - 1).Range.End
            frmReportGenerate.Border vbRange
            
            'Border the data
            vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
            vbRange.End = vbTable.Range.End
            frmReportGenerate.Border vbRange
            
            frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
         End If
         sCurGasType = sGasType
         ReleaseObject vbTable
      
         Set vbRange = vbSection.Range
         vbRange.Start = vbRange.End
         
         lRow = 0
         lRowData = 1
         'lCols = oRptObject.CLayers(1).CComponents.Count
         
         'Set up new table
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
                  On Error Resume Next
                  vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
                  On Error GoTo err_handler
               End If
            Next
         Next
      
         lRow = 1
         frmReportGenerate.DataHeaderText frmReportGenerate.GetGasType(sGasType), vbTable.Cell(lRow, 1).Range
         
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "Well", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "TG", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "C1", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "C2", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "C3", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "iC4", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "nC4", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "iC5", vbTable.Cell(lRow, 9).Range
         frmReportGenerate.DataHeaderText "nC5", vbTable.Cell(lRow, 10).Range
         frmReportGenerate.DataHeaderText "C1/Ctot", vbTable.Cell(lRow, 11).Range
         frmReportGenerate.DataHeaderText "C2/Ctot", vbTable.Cell(lRow, 12).Range
         frmReportGenerate.DataHeaderText "C3/Ctot", vbTable.Cell(lRow, 13).Range
         frmReportGenerate.DataHeaderText "C4/Ctot", vbTable.Cell(lRow, 14).Range
         frmReportGenerate.DataHeaderText "C5/Ctot", vbTable.Cell(lRow, 15).Range
         
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               .LeftPadding = 0
               .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 15 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
            
         
         vbTable.Rows.Add
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Gas_Top_Depth") & " MDRT)", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "ID", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Total_Gas") & ")", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C1") & ")", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C2") & ")", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C3") & ")", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC4") & ")", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC4") & ")", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC5") & ")", vbTable.Cell(lRow, 9).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC5") & ")", vbTable.Cell(lRow, 10).Range
         frmReportGenerate.DataHeaderText "(%)", vbTable.Cell(lRow, 11).Range
         frmReportGenerate.DataHeaderText "(%)", vbTable.Cell(lRow, 12).Range
         frmReportGenerate.DataHeaderText "(%)", vbTable.Cell(lRow, 13).Range
         frmReportGenerate.DataHeaderText "(%)", vbTable.Cell(lRow, 14).Range
         frmReportGenerate.DataHeaderText "(%)", vbTable.Cell(lRow, 15).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         vbTable.Rows.Add
         lRow = lRow + 1
         lRowData = lRow
         For lCol = 1 To 15
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol = 1 Or lCol = 2 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
            End If
         Next
         'vbTable.Rows(lRow).range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      Else
         vbTable.Rows.Add
         lRow = lRow + 1
      End If
      
      Set oRow = vbTable.Rows(lRow)
   
      If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Or Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Gas_Top_Depth", rs.Fields("Gas_Top_Depth").Value)
            sTxt = Format(sTopDepth, "0") '.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & "-"
         If Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Gas_Bottom_Depth", rs.Fields("Gas_Bottom_Depth").Value)
            sTxt = sTxt & Format(sBottomDepth, "0") '.0")
         Else
            sTxt = sTxt & "?"
         End If
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) And Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            If rs.Fields("Gas_Top_Depth").Value = rs.Fields("Gas_Bottom_Depth").Value Then
               sTxt = Format(sTopDepth, "0") '.0")
            End If
         End If
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("WellType").Value) Then
         oRow.Cells(2).Range.Text = rs.Fields("WellType").Value
      End If
      
      If Not IsNull(rs.Fields("Total_Gas").Value) Then
         dTotalGas = cu.getX(sUnitTbl, "Total_Gas", rs.Fields("Total_Gas").Value)
         If StrComp(cu.Label, "Units", vbTextCompare) = 0 Then
            sTxt = Format(dTotalGas, "0")
         Else
            sTxt = Format(dTotalGas, "0.0")
         End If
         oRow.Cells(3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("C1").Value) Then
         dC1 = cu.getX(sUnitTbl, "C1", rs.Fields("C1").Value)
         If dC1 > 0 Then
            sTxt = Format(dC1, "0")
            oRow.Cells(4).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("C2").Value) Then
         dC2 = cu.getX(sUnitTbl, "C2", rs.Fields("C2").Value)
         If dC2 > 0 Then
            sTxt = Format(dC2, "0")
            oRow.Cells(5).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("C3").Value) Then
         dC3 = cu.getX(sUnitTbl, "C3", rs.Fields("C3").Value)
         If dC3 > 0 Then
            sTxt = Format(dC3, "0")
            oRow.Cells(6).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("iC4").Value) Then
         diC4 = cu.getX(sUnitTbl, "iC4", rs.Fields("iC4").Value)
         If diC4 > 0 Then
            sTxt = Format(diC4, "0")
            oRow.Cells(7).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("nC4").Value) Then
         dnC4 = cu.getX(sUnitTbl, "nC4", rs.Fields("nC4").Value)
         If dnC4 > 0 Then
            sTxt = Format(dnC4, "0")
            oRow.Cells(8).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("iC5").Value) Then
         diC5 = cu.getX(sUnitTbl, "iC5", rs.Fields("iC5").Value)
         If diC5 > 0 Then
            sTxt = Format(diC5, "0")
            oRow.Cells(9).Range.Text = sTxt
         End If
      End If
   
      If Not IsNull(rs.Fields("nC5").Value) Then
         dnC5 = cu.getX(sUnitTbl, "nC5", rs.Fields("nC5").Value)
         If dnC5 > 0 Then
            sTxt = Format(dnC5, "0")
            oRow.Cells(10).Range.Text = sTxt
         End If
      End If
   
      dCTotal = dC1 + dC2 + dC3 + diC4 + dnC4 + diC5 + dnC5
      'dCTotal = dCTotal * 100
      
      If dCTotal > 0 Then
         If dC1 > 0 Then
            sTxt = Format(dC1 / dCTotal * 100, "0.00")
            oRow.Cells(11).Range.Text = sTxt
         End If
      
         If dC2 > 0 Then
            sTxt = Format(dC2 / dCTotal * 100, "0.00")
            oRow.Cells(12).Range.Text = sTxt
         End If
      
         If dC3 > 0 Then
            sTxt = Format(dC3 / dCTotal * 100, "0.00")
            oRow.Cells(13).Range.Text = sTxt
         End If
      
         If (diC4 + dnC4) > 0 Then
            sTxt = Format((diC4 + dnC4) / dCTotal * 100, "0.00")
            oRow.Cells(14).Range.Text = sTxt
         End If
      
         If (diC5 + dnC5) > 0 Then
            sTxt = Format((diC5 + dnC5) / dCTotal * 100, "0.00")
            oRow.Cells(15).Range.Text = sTxt
         End If
      End If
   
      rs.MoveNext
   Loop
   
   'Border the Header
   vbRange.Start = vbTable.Rows(lRowData - 3).Cells(1).Range.Start
   vbRange.End = vbTable.Rows(lRowData - 3).Range.End
   frmReportGenerate.Border vbRange
   
   vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   frmReportGenerate.Border vbRange
   
   'Border the data
   vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
   vbRange.End = vbTable.Range.End
   frmReportGenerate.Border vbRange
   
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
   Public Sub WELL_Intervals(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_Intervals(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double, dTotalGas As Double
Dim sHoleID As String
Dim sCurFormationID As String
Dim sFormation As String
Dim sCurFormation As String
Dim dROPMin As Double, dROPMax As Double, dROPAvg As Double
Dim rsFormations As ADODB.Recordset
Dim colForms As Collection
Dim oForm As CFormationDepth

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_Intervals")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Actual_Prognosis_MD,Formation_Name,FTAuto,ST.HoleID "
   sSQL = sSQL & " FROM tblSidetrack ST,Well_Formation_Tops_Table WFT,LU_Formations F "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND WFT.HoleID = ST.HoleID "
   sSQL = sSQL & " AND F.FormationID=WFT.FormationID "
   sSQL = sSQL & " AND Actual_Prognosis_MD IS NOT NULL "
   sSQL = sSQL & " ORDER BY Actual_Prognosis_MD "
   RWEB_Open
   Set rsFormations = New ADODB.Recordset
   rsFormations.CursorLocation = adUseClient
   rsFormations.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsFormations.ActiveConnection = Nothing
   RWEB_Close


   Set colForms = New Collection
   If rsFormations.State = adStateOpen Then
      Do While Not rsFormations.EOF
         Set oForm = New CFormationDepth
         oForm.FTAuto = rsFormations.Fields("FTAuto").Value
         If Not IsNull(rsFormations.Fields("Formation_Name").Value) Then
            oForm.FormationName = rsFormations.Fields("Formation_Name").Value
         End If
         If Not IsNull(rsFormations.Fields("Actual_Prognosis_MD").Value) Then
            oForm.ActualMD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rsFormations.Fields("Actual_Prognosis_MD").Value)
         End If
         oForm.HoleID = rsFormations.Fields("HoleID").Value
         colForms.Add oForm, oForm.FTAuto
         
         rsFormations.MoveNext
      Loop
   End If
   
   sSQL = "SELECT ST.HoleID,Top_Depth, Bottom_Depth, ROP_Min, ROP_Max, ROP_Average, Descriptions, Comments "
   sSQL = sSQL & " FROM Interval_Table I, Morning_Report_Table MR, tblSidetrack ST"
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " AND I.MRAuto = MR.MRAuto "
   sSQL = sSQL & " ORDER BY I.Top_Depth"
      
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
   
   sUnitTbl = "Interval_Table"
   
   ReleaseObject vbTable
   sCurFormation = "ZzZzZz"
   sCurFormationID = "ZzZzZz"
   
   Do While Not rs.EOF
      If Not (vbTable Is Nothing) Then
         frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
         ReleaseObject vbTable
      End If
      
      sTopDepth = cu.getX(sUnitTbl, "Top_Depth", rs.Fields("Top_Depth").Value)
      sBottomDepth = cu.getX(sUnitTbl, "Bottom_Depth", rs.Fields("Bottom_Depth").Value)
      sHoleID = rs.Fields("HoleID").Value
      
Dim bFound As Boolean
Dim sFoundID As String
      For Each oForm In colForms
         If sTopDepth > oForm.ActualMD And sHoleID = oForm.HoleID Then
            bFound = True
            sFoundID = oForm.FTAuto
         End If
      Next
      
      If bFound Then
         If sCurFormationID <> sFoundID Then
         
            sCurFormationID = sFoundID
            Set oForm = colForms(sCurFormationID)
            
            If sCurFormation <> oForm.FormationName Then
               sCurFormation = oForm.FormationName
               'Formation Name
               Set oLayer = oRptObject.CLayers(1)
               
               Set vbRange = vbSection.Range
               vbRange.Start = vbRange.End
               
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)
               vbTable.Cell(1, 1).Width = sngSectionWidth '* (oLayer. oComp.WidthPct / 100)
               frmReportGenerate.DataHeaderText sCurFormation, vbTable.Cell(1, 1).Range
               
               'Border the Header
               vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
               vbRange.End = vbTable.Rows(1).Range.End
               frmReportGenerate.Border vbRange
                  
               frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
               ReleaseObject vbTable
            End If
         End If
      End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      lRowData = 1
      'lCols = oRptObject.CLayers(1).CComponents.Count
      
      For Each oLayer In oRptObject.CLayers
         If oLayer.LayerName <> "Formation" Then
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
         End If
      Next
   
      lRow = 1
      frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "ROP (Range)", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "Av. ROP", vbTable.Cell(lRow + 2, 1).Range
      'ROP_Min, ROP_Max, ROP_Average,
      
      sTxt = ""
      sTxt = Format(sTopDepth, "0.0") & " to " & Format(sBottomDepth, "0.0") & " " & cu.Label & " MDRT"
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
      sTxt = ""
      If Not IsNull(rs.Fields("ROP_Min").Value) Or Not IsNull(rs.Fields("ROP_Max").Value) Then
         If Not IsNull(rs.Fields("ROP_Min").Value) Then
            dROPMin = cu.getX(sUnitTbl, "ROP_Min", rs.Fields("ROP_Min").Value)
            sTxt = Format(dROPMin, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & " to "
         If Not IsNull(rs.Fields("ROP_Max").Value) Then
            dROPMax = cu.getX(sUnitTbl, "ROP_Max", rs.Fields("ROP_Max").Value)
            sTxt = sTxt & Format(dROPMax, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "ROP_Min")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 1, 2).Range
   
      sTxt = ""
      If Not IsNull(rs.Fields("ROP_Average").Value) Then
         dROPAvg = cu.getX(sUnitTbl, "ROP_Average", rs.Fields("ROP_Average").Value)
         sTxt = Format(dROPAvg, "0.0") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 2, 2).Range
   
      sTxt = ""
      If Not IsNull(rs.Fields("Descriptions").Value) Then
         sTxt = rs.Fields("Descriptions").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 3, 1).Range
   
      rs.MoveNext
   Loop
   
   'Border the Header
'   vbRange.Start = vbTable.Rows(lRowData - 3).Cells(1).Range.Start
'   vbRange.End = vbTable.Rows(lRowData - 3).Range.End
'   frmReportGenerate.Border vbRange
'
'   vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
'   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
'   frmReportGenerate.Border vbRange
'
'   'Border the data
'   vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
'   vbRange.End = vbTable.Range.End
'   frmReportGenerate.Border vbRange
   
exit_sub:
   ReleaseObject oForm
   ReleaseObject colForms
   ReleaseObject vbTable
   ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject rsFormations
   ReleaseObject rs
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub WELL_HydrocarbonShows(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   'Dim oRow As Word.Row
#Else
   Public Sub WELL_HydrocarbonShows(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   'Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_HydrocarbonShows")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT ST.HoleID,Top_Depth,Bottom_Depth,Percent_Range,Shows"
   sSQL = sSQL & " FROM MR_Shows_Table S, Morning_Report_Table MR, tblSidetrack ST "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " AND S.MRAuto = MR.MRAuto "
   sSQL = sSQL & " ORDER BY S.Top_Depth"

      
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
   
   sUnitTbl = "MR_Shows_Table"
   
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
   
   lRow = 0
   
   Do While Not rs.EOF
      
      If lRow > 0 Then
         vbTable.Rows.Add
      End If
      lRow = lRow + 1
      
      sTxt = ""
      If Not IsNull(rs.Fields("Top_Depth").Value) Or Not IsNull(rs.Fields("Bottom_Depth").Value) Then
         If Not IsNull(rs.Fields("Top_Depth").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Top_Depth", rs.Fields("Top_Depth").Value)
            sTxt = Format(sTopDepth, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & " to "
         If Not IsNull(rs.Fields("Bottom_Depth").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Bottom_Depth", rs.Fields("Bottom_Depth").Value)
            sTxt = sTxt & Format(sBottomDepth, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "Top_Depth")
      End If
   
      If Not IsNull(rs.Fields("Percent_Range").Value) Then
         sTxt = sTxt & " (" & rs.Fields("Percent_Range").Value & ")"
      End If
      
      If Not IsNull(rs.Fields("Shows").Value) Then
         sTxt = Trim$(sTxt) & " " & rs.Fields("Shows").Value
      End If
      
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range
   
      rs.MoveNext
   Loop
   
exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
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
   Public Sub WELL_MudWater(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_MudWater(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_MudWater")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT ST.HoleID, Report_Date,Report_Number, Type, Mud_Type, Mud_Weight, Viscosity, Fluid_Loss, HTHP_Flag, PV, YP, Solids_pc, "
   sSQL = sSQL & "    pH, Chlorides, KCL_pc, HGS_pc_or_ppb, Oil_pc, Water_pc  "
   'sSQL = sSQL & "    Electrical_Stability, Ester_Water_Ratio, Water_Phase_Sal, WP_CaCl2, Hot_Mud_Weight  "
   sSQL = sSQL & " FROM Morning_Report_Table MR, tblSidetrack ST "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " AND MR.Type = 'W' "
   sSQL = sSQL & " ORDER BY MR.Report_Date,MR.Report_Number "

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
   
   sUnitTbl = "Morning_Report_Table"
   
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
   
   lRow = 1
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Mud Type", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Mud Weight", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Funnel Vis.", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Fluid Loss", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Plastic Vis.", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Yield Point", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Solid", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "pH", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Cl", vbTable.Cell(lRow, 10).Range
   frmReportGenerate.DataHeaderText "KCL", vbTable.Cell(lRow, 11).Range
   frmReportGenerate.DataHeaderText "HGS", vbTable.Cell(lRow, 12).Range 'Bit Hours
   frmReportGenerate.DataHeaderText "Oil", vbTable.Cell(lRow, 13).Range
   frmReportGenerate.DataHeaderText "Water", vbTable.Cell(lRow, 14).Range
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 14 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
         vbTable.Rows.Add
         lRow = lRow + 1
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells(3).Range.Text = "(" & cu.Label(sUnitTbl, "Mud_Weight") & ")"
         oRow.Cells(4).Range.Text = "(" & cu.Label(sUnitTbl, "Viscosity") & ")"
         oRow.Cells(5).Range.Text = "(" & cu.Label(sUnitTbl, "Fluid_Loss") & ")"
         oRow.Cells(6).Range.Text = "(" & cu.Label(sUnitTbl, "PV") & ")"
         oRow.Cells(7).Range.Text = "(" & cu.Label(sUnitTbl, "YP") & ")"
         oRow.Cells(8).Range.Text = "%"
         'oRow.Cells(9).Range.Text = "(" & cu.Label(sUnitTbl, "pH") & ")"
         oRow.Cells(10).Range.Text = "(" & cu.Label(sUnitTbl, "Chlorides") & ")"
         oRow.Cells(11).Range.Text = "%"
         oRow.Cells(12).Range.Text = "%"
         oRow.Cells(13).Range.Text = "%"
         oRow.Cells(14).Range.Text = "%"
   
         With vbTable
            '.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               .LeftPadding = 0
               .RightPadding = 0
               .Borders(wdBorderRight).Visible = True
            End With
            
            'For lCol = 2 To 14 'lCols - 1
            '   With .cell(lRow, lCol)
            '      .LeftPadding = 0
            '      .RightPadding = 0
            '      .Borders(wdBorderRight).Visible = True
            '   End With
            'Next lCol
            
         End With
   
   lRowData = 0
   
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         For lCol = 1 To 14
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol <> 2 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            End If
               
            With vbTable.Cell(lRow, lCol)
               .LeftPadding = 0
               .RightPadding = 0
            End With

         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("Report_Date").Value) Then
         sTxt = Format$(rs.Fields("Report_Date").Value, "dd-Mmm-yy")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Mud_Type").Value) Then
         sTxt = rs.Fields("Mud_Type").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Mud_Weight").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rs.Fields("Mud_Weight").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Viscosity").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Viscosity", rs.Fields("Viscosity").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Fluid_Loss").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Fluid_Loss", rs.Fields("Fluid_Loss").Value), "0.00")
         If Not IsNull(rs.Fields("HTHP_Flag").Value) Then
            If rs.Fields("HTHP_Flag").Value <> 0 Then
               sTxt = sTxt & " *"
            End If
         End If
         oRow.Cells(5).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("PV").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "PV", rs.Fields("PV").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("YP").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "YP", rs.Fields("YP").Value), "0.00")
         oRow.Cells(7).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("Solids_pc").Value) Then
         sTxt = Format$(rs.Fields("Solids_pc").Value, "0.00")
         oRow.Cells(8).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("pH").Value) Then
         sTxt = Format$(rs.Fields("pH").Value, "0.0")
         oRow.Cells(9).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Chlorides").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Chlorides", rs.Fields("Chlorides").Value), "0")
         oRow.Cells(10).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("KCL_pc").Value) Then
         sTxt = Format$(rs.Fields("KCL_pc").Value, "0.0")
         oRow.Cells(11).Range.Text = sTxt
      End If
    
      If Not IsNull(rs.Fields("HGS_pc_or_ppb").Value) Then
         sTxt = Format$(rs.Fields("HGS_pc_or_ppb").Value, "0.0")
         oRow.Cells(12).Range.Text = sTxt
      End If
    
      If Not IsNull(rs.Fields("Oil_pc").Value) Then
         sTxt = Format$(rs.Fields("Oil_pc").Value, "0.0")
         oRow.Cells(13).Range.Text = sTxt
      End If
    
      If Not IsNull(rs.Fields("Water_pc").Value) Then
         sTxt = Format$(rs.Fields("Water_pc").Value, "0.0")
         oRow.Cells(14).Range.Text = sTxt
      End If
    
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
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
   Public Sub WELL_MudOil(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_MudOil(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_MudOil")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT ST.HoleID, Report_Date,Report_Number, Type, Mud_Type, Mud_Weight, Viscosity, Fluid_Loss, HTHP_Flag, PV, YP, Solids_pc, "
   'sSQL = sSQL & "    pH, Chlorides, KCL_pc, HGS_pc_or_ppb, Oil_pc, Water_pc,  "
   sSQL = sSQL & "    Electrical_Stability, Ester_Water_Ratio, Water_Phase_Sal, WP_CaCl2, Hot_Mud_Weight  "
   sSQL = sSQL & " FROM Morning_Report_Table MR, tblSidetrack ST "
   sSQL = sSQL & " WHERE ST.WellID = " & SqlChar(g_WellID)
   sSQL = sSQL & " AND MR.HoleID = ST.HoleID "
   sSQL = sSQL & " AND MR.Type = 'O' "
   sSQL = sSQL & " ORDER BY MR.Report_Date,MR.Report_Number "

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
   
   sUnitTbl = "Morning_Report_Table"
   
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
   
   lRow = 1
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Mud Type", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Mud Weight", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Funnel Vis.", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Fluid Loss", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Plastic Vis.", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Yield Point", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Solid", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Elec. Stability", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Water Phase Sal", vbTable.Cell(lRow, 10).Range
   frmReportGenerate.DataHeaderText "Ester: Water Ratio", vbTable.Cell(lRow, 11).Range
   frmReportGenerate.DataHeaderText "CaCl2", vbTable.Cell(lRow, 12).Range 'Bit Hours
   frmReportGenerate.DataHeaderText "Hot Mud Wgt.", vbTable.Cell(lRow, 13).Range
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 13 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
         vbTable.Rows.Add
         lRow = lRow + 1
         Set oRow = vbTable.Rows(lRow)
         oRow.Cells(3).Range.Text = "(" & cu.Label(sUnitTbl, "Mud_Weight") & ")"
         oRow.Cells(4).Range.Text = "(" & cu.Label(sUnitTbl, "Viscosity") & ")"
         oRow.Cells(5).Range.Text = "(" & cu.Label(sUnitTbl, "Fluid_Loss") & ")"
         oRow.Cells(6).Range.Text = "(" & cu.Label(sUnitTbl, "PV") & ")"
         oRow.Cells(7).Range.Text = "(" & cu.Label(sUnitTbl, "YP") & ")"
         oRow.Cells(8).Range.Text = "%"
         oRow.Cells(9).Range.Text = "(" & cu.Label(sUnitTbl, "Electrical_Stability") & ")"
         oRow.Cells(10).Range.Text = "(" & cu.Label(sUnitTbl, "Water_Phase_Sal") & ")"
         'oRow.Cells(11).Range.Text = "%"
         oRow.Cells(12).Range.Text = "(" & cu.Label(sUnitTbl, "WP_CaCl2") & ")"
         oRow.Cells(13).Range.Text = "(" & cu.Label(sUnitTbl, "Hot_Mud_Weight") & ")"
   
         With vbTable
            '.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               .LeftPadding = 0
               .RightPadding = 0
               .Borders(wdBorderRight).Visible = True
            End With
            
            'For lCol = 2 To 14 'lCols - 1
            '   With .cell(lRow, lCol)
            '      .LeftPadding = 0
            '      .RightPadding = 0
            '      .Borders(wdBorderRight).Visible = True
            '   End With
            'Next lCol
            
         End With
   
   lRowData = 0
   
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         For lCol = 1 To 13
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol <> 2 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            End If
               
            With vbTable.Cell(lRow, lCol)
               .LeftPadding = 0
               .RightPadding = 0
            End With

         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("Report_Date").Value) Then
         sTxt = Format$(rs.Fields("Report_Date").Value, "dd-Mmm-yy")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Mud_Type").Value) Then
         sTxt = rs.Fields("Mud_Type").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Mud_Weight").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rs.Fields("Mud_Weight").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Viscosity").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Viscosity", rs.Fields("Viscosity").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Fluid_Loss").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Fluid_Loss", rs.Fields("Fluid_Loss").Value), "0.00")
         If Not IsNull(rs.Fields("HTHP_Flag").Value) Then
            If rs.Fields("HTHP_Flag").Value <> 0 Then
               sTxt = sTxt & " *"
            End If
         End If
         oRow.Cells(5).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("PV").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "PV", rs.Fields("PV").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("YP").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "YP", rs.Fields("YP").Value), "0.00")
         oRow.Cells(7).Range.Text = sTxt
      End If
     
      If Not IsNull(rs.Fields("Solids_pc").Value) Then
         sTxt = Format$(rs.Fields("Solids_pc").Value, "0.00")
         oRow.Cells(8).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Electrical_Stability").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Electrical_Stability", rs.Fields("Electrical_Stability").Value), "0.00")
         oRow.Cells(9).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Water_Phase_Sal").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Water_Phase_Sal", rs.Fields("Water_Phase_Sal").Value), "0")
         oRow.Cells(10).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Ester_Water_Ratio").Value) Then
         sTxt = rs.Fields("Ester_Water_Ratio").Value
         oRow.Cells(11).Range.Text = sTxt
      End If
    
      If Not IsNull(rs.Fields("WP_CaCl2").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "WP_CaCl2", rs.Fields("WP_CaCl2").Value), "0")
         oRow.Cells(12).Range.Text = sTxt
      End If
    
      If Not IsNull(rs.Fields("Hot_Mud_Weight").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Hot_Mud_Weight", rs.Fields("Hot_Mud_Weight").Value), "0.00")
         oRow.Cells(13).Range.Text = sTxt
      End If
    
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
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
   Public Sub WELL_BitRecord(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_BitRecord(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double
Dim dHours As Single, dMins As Single
Dim dMinROP As Double, dMaxROP As Double, dAvgROP As Double
Dim dMinWOB As Double, dMaxWOB As Double, dAvgWOB As Double
Dim dMinTorque As Double, dMaxTorque As Double, dAvgTorque As Double
Dim dMinFlowRate As Double, dMaxFlowRate As Double, dAvgFlowRate As Double
Dim dMinSPP As Double, dMaxSPP As Double, dAvgSPP As Double
   
   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_BitRecord")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT * "
   sSQL = sSQL & " FROM BitRunData"
   sSQL = sSQL & " WHERE Well_ID = " & SqlChar(g_WellID)
   sSQL = sSQL & " ORDER BY DateIn"

      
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
      frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth 'oRptObject.WidthPct
   End If
   
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
   sUnitTbl = "BitRunData"
   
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
   
   lRow = 1
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Bit No", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Size", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Manufacturer", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Type", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Bit Name", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "IADC Bit Code", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Jets", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Depth In", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Depth Out", vbTable.Cell(lRow, 10).Range
   frmReportGenerate.DataHeaderText "Section", vbTable.Cell(lRow, 11).Range
   frmReportGenerate.DataHeaderText "Bit", vbTable.Cell(lRow, 12).Range 'Bit Hours
   frmReportGenerate.DataHeaderText "Avg ROP", vbTable.Cell(lRow, 13).Range
   frmReportGenerate.DataHeaderText "Avg WOB", vbTable.Cell(lRow, 14).Range
   frmReportGenerate.DataHeaderText "Avg Torque", vbTable.Cell(lRow, 15).Range
   frmReportGenerate.DataHeaderText "Avg FR", vbTable.Cell(lRow, 16).Range
   frmReportGenerate.DataHeaderText "Avg SPP", vbTable.Cell(lRow, 17).Range
   frmReportGenerate.DataHeaderText "IADC Bit Grading", vbTable.Cell(lRow, 18).Range
   frmReportGenerate.DataHeaderText "Remarks", vbTable.Cell(lRow, 19).Range
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 19 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
         vbTable.Rows.Add
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "BitSize") & ")", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthIn") & ")", vbTable.Cell(lRow, 9).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthOut") & ")", vbTable.Cell(lRow, 10).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthOut") & ")", vbTable.Cell(lRow, 11).Range
         frmReportGenerate.DataHeaderText "Hours", vbTable.Cell(lRow, 12).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_ROP") & ")", vbTable.Cell(lRow, 13).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_WOB") & ")", vbTable.Cell(lRow, 14).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_Torq") & ")", vbTable.Cell(lRow, 15).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_FlowRate") & ")", vbTable.Cell(lRow, 16).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_SPP") & ")", vbTable.Cell(lRow, 17).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 18).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 19).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               .LeftPadding = 0
               .RightPadding = 0
               .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 19 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         For lCol = 1 To 19
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol <> 19 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            End If
               
               With vbTable.Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
               End With

         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      'sTxt = ""
      If Not IsNull(rs.Fields("DateIn").Value) Then
         sTxt = Format(rs.Fields("DateIn").Value, "dd-Mmm-yy")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitRunNo").Value) Then
         sTxt = rs.Fields("BitRunNo").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitSize").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "BitSize", rs.Fields("BitSize").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitMaker").Value) Then
         sTxt = rs.Fields("BitMaker").Value
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitType").Value) Then
         sTxt = rs.Fields("BitType").Value
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitName").Value) Then
         sTxt = rs.Fields("BitName").Value
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitCode").Value) Then
         sTxt = rs.Fields("BitCode").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("No_Jets").Value) Then
         sTxt = Format(rs.Fields("No_Jets").Value, "0")
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      'sTxt = ""
      sTopDepth = 0
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         sTopDepth = cu.getX(sUnitTbl, "DepthIn", rs.Fields("DepthIn").Value)
         sTxt = Format(sTopDepth, "0.00")
         oRow.Cells(9).Range.Text = sTxt
      End If
   
      'sTxt = ""
      sBottomDepth = 0
      If Not IsNull(rs.Fields("DepthOut").Value) Then
         sBottomDepth = cu.getX(sUnitTbl, "DepthOut", rs.Fields("Depthout").Value)
         sTxt = Format(sBottomDepth, "0.00")
         oRow.Cells(10).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("DepthIn").Value) And (Not IsNull(rs.Fields("DepthOut").Value)) Then
         sTxt = Format(sBottomDepth - sTopDepth, "0.00")
         oRow.Cells(11).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("DateIn").Value) And (Not IsNull(rs.Fields("DateOut").Value)) Then
         'dHours = DateDiff("h", rs.Fields("DateIn").Value, rs.Fields("DateOut").Value)
         dMins = DateDiff("n", rs.Fields("DateIn").Value, rs.Fields("DateOut").Value)
         dMins = Abs(dMins)
         dHours = dMins \ 60
         dMins = dMins - (dHours * 60)
         sTxt = Format(dHours, "0") & ":" & Format(dMins, "00")
         oRow.Cells(12).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 12).Range
   
      'sTxt = ""
      'dMinROP = 0: dMaxROP = 0: dAvgROP = 0
      'If Not IsNull(rs.Fields("Min_ROP").Value) Then
      '   dMinROP = cu.getX(sUnitTbl, "Min_ROP", rs.Fields("Min_ROP").Value)
      'End If
      'If Not IsNull(rs.Fields("Max_ROP").Value) Then
      '   dMaxROP = cu.getX(sUnitTbl, "Max_ROP", rs.Fields("Max_ROP").Value)
      'End If
      If Not IsNull(rs.Fields("Avg_ROP").Value) Then
         dAvgROP = cu.getX(sUnitTbl, "Avg_ROP", rs.Fields("Avg_ROP").Value)
         sTxt = Format(dAvgROP, "0.0")
         oRow.Cells(13).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 13).Range
   
      'sTxt = ""
      'dMinWOB = 0: dMaxWOB = 0: dAvgWOB = 0
      'If Not IsNull(rs.Fields("Min_WOB").Value) Then
      '   dMinWOB = cu.getX(sUnitTbl, "Min_WOB", rs.Fields("Min_WOB").Value)
      'End If
      'If Not IsNull(rs.Fields("Max_WOB").Value) Then
      '   dMaxWOB = cu.getX(sUnitTbl, "Max_WOB", rs.Fields("Max_WOB").Value)
      'End If
      If Not IsNull(rs.Fields("Avg_WOB").Value) Then
         dAvgWOB = cu.getX(sUnitTbl, "Avg_WOB", rs.Fields("Avg_WOB").Value)
         sTxt = Format(dAvgWOB, "0.0")
         oRow.Cells(14).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 14).Range
   
      'sTxt = ""
      'dMinTorque = 0: dMaxTorque = 0: dAvgTorque = 0
      'If Not IsNull(rs.Fields("Min_Torq").Value) Then
      '   dMinTorque = cu.getX(sUnitTbl, "Min_Torq", rs.Fields("Min_Torq").Value)
      'End If
      'If Not IsNull(rs.Fields("Max_Torq").Value) Then
      '   dMaxTorque = cu.getX(sUnitTbl, "Max_Torq", rs.Fields("Max_Torq").Value)
      'End If
      If Not IsNull(rs.Fields("Avg_Torq").Value) Then
         dAvgTorque = cu.getX(sUnitTbl, "Avg_Torq", rs.Fields("Avg_Torq").Value)
         sTxt = Format(dAvgTorque, "0.0")
         oRow.Cells(15).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 15).Range
   
      'sTxt = ""
      'dMinFlowRate = 0: dMaxFlowRate = 0: dAvgFlowRate = 0
      'If Not IsNull(rs.Fields("Min_FlowRate").Value) Then
      '   dMinFlowRate = cu.getX(sUnitTbl, "Min_FlowRate", rs.Fields("Min_FlowRate").Value)
      'End If
      'If Not IsNull(rs.Fields("Max_FlowRate").Value) Then
      '   dMaxFlowRate = cu.getX(sUnitTbl, "Max_FlowRate", rs.Fields("Max_FlowRate").Value)
      'End If
      If Not IsNull(rs.Fields("Avg_FlowRate").Value) Then
         dAvgFlowRate = cu.getX(sUnitTbl, "Avg_FlowRate", rs.Fields("Avg_FlowRate").Value)
         sTxt = Format(dAvgFlowRate, "0.0")
         oRow.Cells(16).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 16).Range
   
      'sTxt = ""
      'dMinSPP = 0: dMaxSPP = 0: dAvgSPP = 0
      'If Not IsNull(rs.Fields("Min_SPP").Value) Then
      '   dMinSPP = cu.getX(sUnitTbl, "Min_SPP", rs.Fields("Min_SPP").Value)
      'End If
      'If Not IsNull(rs.Fields("Max_SPP").Value) Then
      '   dMaxSPP = cu.getX(sUnitTbl, "Max_SPP", rs.Fields("Max_SPP").Value)
      'End If
      If Not IsNull(rs.Fields("Avg_SPP").Value) Then
         dAvgSPP = cu.getX(sUnitTbl, "Avg_SPP", rs.Fields("Avg_SPP").Value)
         sTxt = Format(dAvgSPP, "0.0")
         oRow.Cells(17).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 17).Range
   
      'sTxt = ""
      If Not IsNull(rs.Fields("IADC_BitGrade").Value) Then
         sTxt = rs.Fields("IADC_BitGrade").Value
         oRow.Cells(18).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 18).Range
   
      'sTxt = ""
      If Not IsNull(rs.Fields("Comments").Value) Then
         sTxt = rs.Fields("Comments").Value
         oRow.Cells(19).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 19).Range
   
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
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
   Public Sub WELL_BitRecordRange(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WELL_BitRecordRange(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double
Dim dHours As Single, dMins As Single
Dim dMinROP As Double, dMaxROP As Double, dAvgROP As Double
Dim dMinWOB As Double, dMaxWOB As Double, dAvgWOB As Double
Dim dMinTorque As Double, dMaxTorque As Double, dAvgTorque As Double
Dim dMinFlowRate As Double, dMaxFlowRate As Double, dAvgFlowRate As Double
Dim dMinSPP As Double, dMaxSPP As Double, dAvgSPP As Double
   
   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WELL_BitRecordRange")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT * "
   sSQL = sSQL & " FROM BitRunData"
   sSQL = sSQL & " WHERE Well_ID = " & SqlChar(g_WellID)
   sSQL = sSQL & " ORDER BY DateIn"

      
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
      frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth 'oRptObject.WidthPct
   End If
   
   If rs.BOF Or rs.EOF Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
   sUnitTbl = "BitRunData"
   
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
   
   lRow = 1
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Bit No", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Size", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Manufacturer", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Type", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Bit Name", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "IADC Bit Code", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Jets", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Depth In", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Depth Out", vbTable.Cell(lRow, 10).Range
   frmReportGenerate.DataHeaderText "Section", vbTable.Cell(lRow, 11).Range
   frmReportGenerate.DataHeaderText "Bit", vbTable.Cell(lRow, 12).Range 'Bit Hours
   frmReportGenerate.DataHeaderText "ROP", vbTable.Cell(lRow, 13).Range
   frmReportGenerate.DataHeaderText "WOB", vbTable.Cell(lRow, 14).Range
   frmReportGenerate.DataHeaderText "Torque", vbTable.Cell(lRow, 15).Range
   frmReportGenerate.DataHeaderText "FR", vbTable.Cell(lRow, 16).Range
   frmReportGenerate.DataHeaderText "SPP", vbTable.Cell(lRow, 17).Range
   frmReportGenerate.DataHeaderText "IADC Bit Grading", vbTable.Cell(lRow, 18).Range
   frmReportGenerate.DataHeaderText "Remarks", vbTable.Cell(lRow, 19).Range
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 19 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
         vbTable.Rows.Add
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "BitSize") & ")", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthIn") & ")", vbTable.Cell(lRow, 9).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthOut") & ")", vbTable.Cell(lRow, 10).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "DepthOut") & ")", vbTable.Cell(lRow, 11).Range
         frmReportGenerate.DataHeaderText "Hours", vbTable.Cell(lRow, 12).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_ROP") & ")", vbTable.Cell(lRow, 13).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_WOB") & ")", vbTable.Cell(lRow, 14).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_Torq") & ")", vbTable.Cell(lRow, 15).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_FlowRate") & ")", vbTable.Cell(lRow, 16).Range
         frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Min_SPP") & ")", vbTable.Cell(lRow, 17).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 18).Range
         frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 19).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               .LeftPadding = 0
               .RightPadding = 0
               .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 19 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
   
   lRowData = 0
   Do While Not rs.EOF
      
      'If lRow > 0 Then
      '   vbTable.Rows.Add
      'End If
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         For lCol = 1 To 19
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol <> 19 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            End If
               
               With vbTable.Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
               End With

         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      'sTxt = ""
      If Not IsNull(rs.Fields("DateIn").Value) Then
         sTxt = Format(rs.Fields("DateIn").Value, "dd-Mmm-yy")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitRunNo").Value) Then
         sTxt = rs.Fields("BitRunNo").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitSize").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "BitSize", rs.Fields("BitSize").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      'sTxt = ""
      If Not IsNull(rs.Fields("BitMaker").Value) Then
         sTxt = rs.Fields("BitMaker").Value
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitType").Value) Then
         sTxt = rs.Fields("BitType").Value
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitName").Value) Then
         sTxt = rs.Fields("BitName").Value
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("BitCode").Value) Then
         sTxt = rs.Fields("BitCode").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("No_Jets").Value) Then
         sTxt = Format(rs.Fields("No_Jets").Value, "0")
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      'sTxt = ""
      sTopDepth = 0
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         sTopDepth = cu.getX(sUnitTbl, "DepthIn", rs.Fields("DepthIn").Value)
         sTxt = Format(sTopDepth, "0.00")
         oRow.Cells(9).Range.Text = sTxt
      End If
   
      'sTxt = ""
      sBottomDepth = 0
      If Not IsNull(rs.Fields("DepthOut").Value) Then
         sBottomDepth = cu.getX(sUnitTbl, "DepthOut", rs.Fields("Depthout").Value)
         sTxt = Format(sBottomDepth, "0.00")
         oRow.Cells(10).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("DepthIn").Value) And (Not IsNull(rs.Fields("DepthOut").Value)) Then
         sTxt = Format(sBottomDepth - sTopDepth, "0.00")
         oRow.Cells(11).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("DateIn").Value) And (Not IsNull(rs.Fields("DateOut").Value)) Then
         'dHours = DateDiff("h", rs.Fields("DateIn").Value, rs.Fields("DateOut").Value)
         dMins = DateDiff("n", rs.Fields("DateIn").Value, rs.Fields("DateOut").Value)
         dMins = Abs(dMins)
         dHours = dMins \ 60
         dMins = dMins - (dHours * 60)
         sTxt = Format(dHours, "0") & ":" & Format(dMins, "00")
         oRow.Cells(12).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 12).Range
   
      If Not IsNull(rs.Fields("Min_ROP").Value) And (Not IsNull(rs.Fields("Max_ROP").Value)) Then
         'sTxt = ""
         'dMinROP = 0: dMaxROP = 0: dAvgROP = 0
         If Not IsNull(rs.Fields("Min_ROP").Value) Then
            dMinROP = cu.getX(sUnitTbl, "Min_ROP", rs.Fields("Min_ROP").Value)
            sTxt = Format$(dMinROP, "0")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Max_ROP").Value) Then
            dMaxROP = cu.getX(sUnitTbl, "Max_ROP", rs.Fields("Max_ROP").Value)
            sTxt = sTxt & "-" & Format$(dMaxROP, "0")
         Else
            sTxt = sTxt & "-?"
         End If
         'If Not IsNull(rs.Fields("Avg_ROP").Value) Then
         '   dAvgROP = cu.getX(sUnitTbl, "Avg_ROP", rs.Fields("Avg_ROP").Value)
         '   'sTxt = Format(dAvgROP, "0.0")
         '   'oRow.Cells(13).Range.Text = sTxt
         'End If
         oRow.Cells(13).Range.Text = sTxt
      End If
   
   
      If Not IsNull(rs.Fields("Min_ROP").Value) And (Not IsNull(rs.Fields("Max_ROP").Value)) Then
         'sTxt = ""
         'dMinWOB = 0: dMaxWOB = 0: dAvgWOB = 0
         If Not IsNull(rs.Fields("Min_WOB").Value) Then
            dMinWOB = cu.getX(sUnitTbl, "Min_WOB", rs.Fields("Min_WOB").Value)
            sTxt = Format$(dMinWOB, "0")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Max_WOB").Value) Then
            dMaxWOB = cu.getX(sUnitTbl, "Max_WOB", rs.Fields("Max_WOB").Value)
            sTxt = sTxt & "-" & Format$(dMaxWOB, "0")
         Else
            sTxt = sTxt & "-?"
         End If
         'If Not IsNull(rs.Fields("Avg_WOB").Value) Then
         '   dAvgWOB = cu.getX(sUnitTbl, "Avg_WOB", rs.Fields("Avg_WOB").Value)
         '   sTxt = Format(dAvgWOB, "0.0")
         'End If
         oRow.Cells(14).Range.Text = sTxt
      End If
      
      
      If Not IsNull(rs.Fields("Min_Torq").Value) And (Not IsNull(rs.Fields("Max_Torq").Value)) Then
         'sTxt = ""
         'dMinTorque = 0: dMaxTorque = 0: dAvgTorque = 0
         If Not IsNull(rs.Fields("Min_Torq").Value) Then
            dMinTorque = cu.getX(sUnitTbl, "Min_Torq", rs.Fields("Min_Torq").Value)
            sTxt = Format$(dMinTorque, "0")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Max_Torq").Value) Then
            dMaxTorque = cu.getX(sUnitTbl, "Max_Torq", rs.Fields("Max_Torq").Value)
            sTxt = sTxt & "-" & Format$(dMaxTorque, "0")
         Else
            sTxt = sTxt & "-?"
         End If
         'If Not IsNull(rs.Fields("Avg_Torq").Value) Then
         '   dAvgTorque = cu.getX(sUnitTbl, "Avg_Torq", rs.Fields("Avg_Torq").Value)
         '   sTxt = Format(dAvgTorque, "0.0")
         '   oRow.Cells(15).Range.Text = sTxt
         'End If
         oRow.Cells(15).Range.Text = sTxt
      End If
      
      
      If Not IsNull(rs.Fields("Min_FlowRate").Value) And (Not IsNull(rs.Fields("Max_FlowRate").Value)) Then
         'sTxt = ""
         'dMinFlowRate = 0: dMaxFlowRate = 0: dAvgFlowRate = 0
         If Not IsNull(rs.Fields("Min_FlowRate").Value) Then
            dMinFlowRate = cu.getX(sUnitTbl, "Min_FlowRate", rs.Fields("Min_FlowRate").Value)
            sTxt = Format$(dMinFlowRate, "0")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Max_FlowRate").Value) Then
            dMaxFlowRate = cu.getX(sUnitTbl, "Max_FlowRate", rs.Fields("Max_FlowRate").Value)
            sTxt = sTxt & "-" & Format$(dMaxFlowRate, "0")
         Else
            sTxt = sTxt & "-?"
         End If
         'If Not IsNull(rs.Fields("Avg_FlowRate").Value) Then
         '   dAvgFlowRate = cu.getX(sUnitTbl, "Avg_FlowRate", rs.Fields("Avg_FlowRate").Value)
         '   sTxt = Format(dAvgFlowRate, "0.0")
         '   oRow.Cells(16).Range.Text = sTxt
         'End If
         oRow.Cells(16).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Min_SPP").Value) And (Not IsNull(rs.Fields("Max_SPP").Value)) Then
         'sTxt = ""
         'dMinSPP = 0: dMaxSPP = 0: dAvgSPP = 0
         If Not IsNull(rs.Fields("Min_SPP").Value) Then
            dMinSPP = cu.getX(sUnitTbl, "Min_SPP", rs.Fields("Min_SPP").Value)
            sTxt = Format$(dMinSPP, "0")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Max_SPP").Value) Then
            dMaxSPP = cu.getX(sUnitTbl, "Max_SPP", rs.Fields("Max_SPP").Value)
            sTxt = sTxt & "-" & Format$(dMaxSPP, "0")
         Else
            sTxt = sTxt & "-?"
         End If
         'If Not IsNull(rs.Fields("Avg_SPP").Value) Then
         '   dAvgSPP = cu.getX(sUnitTbl, "Avg_SPP", rs.Fields("Avg_SPP").Value)
         '   sTxt = Format(dAvgSPP, "0.0")
         '   oRow.Cells(17).Range.Text = sTxt
         'End If
         oRow.Cells(17).Range.Text = sTxt
      End If
   
      'sTxt = ""
      If Not IsNull(rs.Fields("IADC_BitGrade").Value) Then
         sTxt = rs.Fields("IADC_BitGrade").Value
         oRow.Cells(18).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 18).Range
   
      'sTxt = ""
      If Not IsNull(rs.Fields("Comments").Value) Then
         sTxt = rs.Fields("Comments").Value
         oRow.Cells(19).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 19).Range
   
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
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
   Public Sub Well_BottomHoleLocation(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub Well_BottomHoleLocation(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim lCol As Long
Dim sngRowWidth As Single
Dim oComp As PDSIReport.CComponent
Dim sTxt As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("Well_BottomHoleLocation")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      ' Get all bottom hole locations for this well
      sSQL = "SELECT HoleID,WellType,Lat_Deg,Lat_Min,Lat_Sec,Long_Deg,Long_Min,Long_Sec,Northing,Easting "
      sSQL = sSQL & " FROM tblSidetrack "
      sSQL = sSQL & " WHERE tblSidetrack.WellID = " & SqlGUID(g_WellID)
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
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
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
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 4)
'      lRow = 1
'
'      Set oLayer = oRptObject.CLayers(1)
'
'      With vbTable
'         .Cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
'         .Cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
'         .Cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
'         .Cell(lRow, 4).Width = sngSectionWidth - .Cell(lRow, 1).Width - .Cell(lRow, 2).Width - .Cell(lRow, 3).Width
'         '.Cell(lRow + 1, 1).Width = .Cell(lRow, 1).Width
'         '.Cell(lRow + 1, 2).Width = .Cell(lRow, 2).Width
'         '.Cell(lRow + 1, 3).Width = .Cell(lRow, 3).Width
'         '.Cell(lRow + 1, 4).Width = .Cell(lRow, 4).Width
'      End With
'
'      DataHeaderText "Casing String", vbTable.Cell(lRow, 1).Range
'      DataHeaderText "MDRT", vbTable.Cell(lRow, 2).Range
'      DataHeaderText "TVDRT", vbTable.Cell(lRow, 3).Range
'
'      DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
'      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe") & ")", vbTable.Cell(lRow + 1, 2).Range
'      DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe_Depth_TVDRT") & ")", vbTable.Cell(lRow + 1, 3).Range
      
      lRow = 0 'lRow + 1
      lRowData = lRow
      
      If rs.BOF Or rs.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      Do While Not rs.EOF
         
         'If rs.Fields("WellType").Value <> sCurrWellType Then
            
            lRowData = lRow + 1
            
            'Set up new table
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
                     On Error Resume Next
                     vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
                     On Error GoTo err_handler
                  End If
               Next
            Next
         
            sCurrWellType = rs.Fields("WellType").Value
            If UCase(sCurrWellType) <> "MAIN" Then
               vbTable.Rows.Add
               lRow = lRow + 1
               vbTable.Rows(lRow - 2).Cells.Merge
               frmReportGenerate.DataHeaderText sCurrWellType, vbTable.Cell(lRow - 2, 1).Range
               vbTable.Cell(lRow - 2, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.1)
            End If
         'End If
         
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
'         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
'         lRow = lRow + 1
         
         'Size the columns
'         vbTable.rows(lRow).Cells(1).Width = vbTable.rows(lRowData).Cells(1).Width
'         vbTable.rows(lRow).Cells(2).Width = vbTable.rows(lRowData).Cells(2).Width
'         vbTable.rows(lRow).Cells(3).Width = vbTable.rows(lRowData).Cells(3).Width
         
         frmReportGenerate.DataHeaderText "Latitude", vbTable.Cell(lRow - 1, 1).Range
         vbTable.Cell(lRow - 1, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.4)
         frmReportGenerate.DataHeaderText "Longitude", vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Range.Paragraphs(1).LeftIndent = vbWord.CentimetersToPoints(0.4)
         frmReportGenerate.DataHeaderText "Northing (m)", vbTable.Cell(lRow - 1, 3).Range
         frmReportGenerate.DataHeaderText "Easting (m)", vbTable.Cell(lRow, 3).Range
         
         sTxt = ""
         If Not IsNull(rs.Fields("Lat_Deg").Value) Then
            sTxt = Format$(Abs(rs.Fields("Lat_Deg").Value), "000") & Chr$(176)
            sTxt = sTxt & " " & Format$(rs.Fields("Lat_Min").Value, "00") & "'"
            sTxt = sTxt & " " & Format$(rs.Fields("Lat_Sec").Value, "00.000") & Chr$(34)
            If rs.Fields("Lat_Deg").Value < 0 Then
               sTxt = sTxt & " South"
            Else
               sTxt = sTxt & " North"
            End If
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow - 1, 2).Range
         
         sTxt = ""
         If Not IsNull(rs.Fields("Long_Deg").Value) Then
            sTxt = Format$(Abs(rs.Fields("Long_Deg").Value), "000") & Chr$(176)
            sTxt = sTxt & " " & Format$(rs.Fields("Long_Min").Value, "00") & "'"
            sTxt = sTxt & " " & Format$(rs.Fields("Long_Sec").Value, "00.000") & Chr$(34)
            If rs.Fields("Long_Deg").Value < 0 Then
               sTxt = sTxt & " West"
            Else
               sTxt = sTxt & " East"
            End If
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
         
         sTxt = ""
         If Not IsNull(rs.Fields("Northing").Value) Then
            sTxt = Format$(Abs(rs.Fields("Northing").Value), "###,##0.000")
            If rs.Fields("Northing").Value < 0 Then
               sTxt = sTxt & " S"
            Else
               sTxt = sTxt & " N"
            End If
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow - 1, 4).Range
         
         sTxt = ""
         If Not IsNull(rs.Fields("Easting").Value) Then
            sTxt = Format$(Abs(rs.Fields("Easting").Value), "###,##0.000")
            If rs.Fields("Northing").Value < 0 Then
               sTxt = sTxt & " W"
            Else
               sTxt = sTxt & " E"
            End If
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         
         rs.MoveNext
      Loop
      
      'Border the data
      'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.Start = vbTable.Cell(1, 1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
exit_sub:
   ReleaseObject cu
   ReleaseObject oRptObject
   ReleaseObject oLayer

   ReleaseObject oComp
   ReleaseObject vbRange
   ReleaseObject vbTable
   ReleaseObject vbSection
   Exit Sub

err_handler:
   'RaiseEvent stdFuncs.PassError(30, "Hi")
   Resume exit_sub
   Resume Next
End Sub

