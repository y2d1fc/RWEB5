Attribute VB_Name = "modRotarySWC"
Option Explicit

#If EarlyBind Then
   Public Sub RSWC_Data(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub RSWC_Data(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngElapsed As Single
Dim sngTotalElapsed As Single
Dim sngCumTotalElapsed As Single
Dim bNewRun As Boolean
Dim sCurRunID As String
Dim sCurDate As String
Dim bNewDate As Boolean
Dim bBorderHeading As Boolean
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("RSWC_Data")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT C.coreno,C.core_depth,C.coring_time,C.bit_travel,C.pc_cut,C.cut_length, "
         sSQL = sSQL & "    C.rec_length,C.rec_quality,C.sep_disk,C.sep_disk_type,C.comments "
         sSQL = sSQL & " FROM tblMcores C,Wireline_Run_Table R "
         sSQL = sSQL & " WHERE C.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sRSWCAuto)
         sSQL = sSQL & " ORDER BY C.coreno"
      Else
      '    C.coreno,C.core_depth,C.coring_time,C.bit_travel,C.pc_cut,C.cut_length,C.rec_length,C.rec_quality,C.sep_disk,C.sep_disk_type,C.comments
         sSQL = sSQL & " SELECT C.coreno,C.core_depth,C.coring_time,C.bit_travel,C.pc_cut,C.cut_length, "
         sSQL = sSQL & "    C.rec_length,C.rec_quality,C.sep_disk,C.sep_disk_type,C.comments "
         sSQL = sSQL & " FROM tblMcores C INNER JOIN Wireline_Run_Table R ON C.WRAuto = R.WRAuto"
         sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sRSWCAuto)
         sSQL = sSQL & " ORDER BY C.coreno"
      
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
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      End If
      
      If rsWell.BOF Or rsWell.EOF Then
         frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
         GoTo exit_sub
      End If
      
      ReleaseObject vbTable
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      lRowData = 1
      lCols = oRptObject.CLayers(1).CComponents.Count
      
      For Each oLayer In oRptObject.CLayers
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, lCols)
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
      'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      'vbRange.End = vbTable.Range.End
      'frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Core #", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Core Depth", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Coring Time", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Bit Travel", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Cut %", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Cut Length", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Rec. Length", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "Rec. Quality", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "Sep. Disk Used?", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "Sep. Disk Type", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData, 11).Range

            With vbTable
               .Rows(lRowData).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               
               With .Cell(lRowData, 1)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                     .Borders(wdBorderRight).Visible = True
               End With
               
               For lCol = 2 To lCols - 1
                  With .Cell(lRowData, lCol)
                     .LeftPadding = 0
                     .RightPadding = 0
                     .Borders(wdBorderRight).Visible = True
                  End With
               Next lCol
               
               With .Cell(lRowData, 11)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
               End With
               
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "tblMcores"
      
      vbTable.Cell(lRowData, 1).Range.Text = ""
      vbTable.Cell(lRowData, 2).Range.Text = "(" & cu.Label(sUnitTbl, "core_depth") & ")"
      vbTable.Cell(lRowData, 3).Range.Text = "(" & cu.Label(sUnitTbl, "coring_time") & ")"
      vbTable.Cell(lRowData, 4).Range.Text = "(" & cu.Label(sUnitTbl, "bit_travel") & ")"
      vbTable.Cell(lRowData, 5).Range.Text = ""
      vbTable.Cell(lRowData, 6).Range.Text = "(" & cu.Label(sUnitTbl, "cut_length") & ")"
      vbTable.Cell(lRowData, 7).Range.Text = "(" & cu.Label(sUnitTbl, "rec_length") & ")"
      vbTable.Cell(lRowData, 8).Range.Text = ""
      vbTable.Cell(lRowData, 9).Range.Text = ""
      vbTable.Cell(lRowData, 10).Range.Text = ""
      vbTable.Cell(lRowData, 11).Range.Text = ""
      
      'vbTable.Rows(lRowData).Range.ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
      
   bNewRun = True
   sCurRunID = ""
   sCurDate = ""
   bFirstRow = True
   
   sngTotalElapsed = 0
   sngCumTotalElapsed = 0
   
   Do While Not rsWell.EOF
         
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         
         If Not bFirstRow Then
            'vbTable.Cell(lRow, 1).Select
            'vbRange.Insert
            'frmReportGenerate.vbWord.Selection.InsertRowsBelow (1)
            vbTable.Rows.Add
         Else
            'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, lCols)
            vbTable.Rows.Add
            lRowData = lRowData + 1
         End If
         
         lRow = lRow + 1
      
         'If bNewRun Then
         '   bNewRun = False
         '   'Border the data
         '   vbRange.Start = vbTable.Rows(lRow - 1).Range.Start
         '   vbRange.End = vbTable.Rows(lRow - 1).Range.End
         '   frmReportGenerate.Border vbRange
         '   lRowData = lRow
         'End If
         
         If bFirstRow Then
            With vbTable
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 8).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 9).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 10).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 11).Range
               
               .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               
               With .Cell(lRow, 1)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               For lCol = 2 To lCols - 1
                  With .Cell(lRow, lCol)
                     If Not lCol = 1 Then
                        .LeftPadding = 0
                        .RightPadding = 0
                     End If
                     .Borders(wdBorderRight).Visible = True
                  End With
               Next lCol
               
               With .Cell(lRow, 11)
                  '.Width = vbTable.Cell(1, 7).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  '.Borders(-4).Visible = True
               End With
               
            End With
         End If
         bFirstRow = False
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("coreno").Value) Then
            sTxt = rsWell.Fields("coreno").Value
         End If
         vbTable.Cell(lRow, 1).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("core_depth").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "core_depth", rsWell.Fields("core_depth").Value), "0.0")
         End If
         vbTable.Cell(lRow, 2).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("coring_time").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "coring_time", rsWell.Fields("coring_time").Value), "0.0")
         End If
         vbTable.Cell(lRow, 3).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("bit_travel").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "bit_travel", rsWell.Fields("bit_travel").Value), "0.00")
         End If
         vbTable.Cell(lRow, 4).Range = sTxt

         sTxt = ""
         If Not IsNull(rsWell.Fields("pc_cut").Value) Then
            sTxt = Format(rsWell.Fields("pc_cut").Value, "0")
         End If
         vbTable.Cell(lRow, 5).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("cut_length").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "cut_length", rsWell.Fields("cut_length").Value), "0.00")
         End If
         vbTable.Cell(lRow, 6).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("rec_length").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "rec_length", rsWell.Fields("rec_length").Value), "0.00")
         End If
         vbTable.Cell(lRow, 7).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("rec_quality").Value) Then
            sTxt = rsWell.Fields("rec_quality").Value
         End If
         vbTable.Cell(lRow, 8).Range = sTxt
         
         sTxt = "No"
         If Not IsNull(rsWell.Fields("sep_disk").Value) Then
            If rsWell.Fields("sep_disk").Value <> 0 Then
               sTxt = "Yes"
            End If
         End If
         vbTable.Cell(lRow, 9).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("sep_disk_type").Value) Then
            sTxt = rsWell.Fields("sep_disk_type").Value
         End If
         vbTable.Cell(lRow, 10).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("comments").Value) Then
            sTxt = rsWell.Fields("comments").Value
         End If
         vbTable.Cell(lRow, 11).Range = sTxt
         
         rsWell.MoveNext
   Loop
      
   'Border the header
   vbRange.Start = vbTable.Rows(1).Range.Start
   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   frmReportGenerate.Border vbRange
   
   'Border the data
   vbRange.Start = vbTable.Rows(lRowData).Range.Start
   vbRange.End = vbTable.Rows(lRow).Range.End
   frmReportGenerate.Border vbRange
      
exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   'ReleaseObject rs
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub RSWC_Descriptions(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub RSWC_Descriptions(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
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
Dim sRSWCAuto As String
Dim sThisRSWCAuto As String
Dim lBoldLen As Long
Dim lRowData As Long
Dim sngFluro As Single

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("RSWC_Descriptions")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr


   sSQL = " SELECT C.MCAuto,CD.Lithology_PC, CD.Descriptions, CD.Fluorescence, CD.Fluorescence_PC, "
   sSQL = sSQL & "     C.coreno, C.core_depth, LD.Long_Desc LithDesc, LD1.Long_Desc QualDesc"
   sSQL = sSQL & " FROM  (((tblMCoreDescriptions CD INNER JOIN tblMcores C ON CD.MCAuto = C.MCAuto)"
   sSQL = sSQL & "    INNER JOIN LU_Litho_Dictionary LD ON CD.Lithology = LD.Litho_Id)"
   sSQL = sSQL & "    LEFT OUTER JOIN LU_Litho_Dictionary LD1 ON CD.Lithology_Qualifier = LD1.Litho_Id)"
   sSQL = sSQL & " WHERE C.WRAuto = " & SqlChar(frmReportGenerate.sRSWCAuto)
   sSQL = sSQL & " ORDER BY C.coreno"
      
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
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 3)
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
      
      'vbTable.Cell(lRow, 1).Select
      'vbWord.selection.InsertRowsBelow 1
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
      
      frmReportGenerate.DataHeaderText "Core #", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "Core Depth", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataHeaderText "Lithology / Show", vbTable.Cell(lRow, 3).Range
      
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("tblMcores", "core_depth") & ")", vbTable.Cell(lRow + 1, 2).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 3).Range
      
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

         'vbTable.Cell(lRow - 1, 1).Select
         'vbWord.selection.InsertRowsBelow (1)
         vbTable.Rows.Add

      End If
      
      sRSWCAuto = ""
      
Dim dtStart As Date
Dim dtNow As Date
Dim dtLast As Date
Dim sProcTxt As String

Dim lTickNow
Dim lTickLast

      dtStart = Now
      dtLast = Now
      
      'lTickLast = GetTickCount
      
      Do While Not rs.EOF
         'dtNow = Now
         lTickLast = lTickNow
         'lTickNow = GetTickCount
         
         sProcTxt = lRow
         
         'lblProcessDetail.Caption = sProcTxt & " - " & (lTickNow - lTickLast) & " (ticks)" '& DateDiff("s", dtNow, dtLast) & "s"
         'lblProcessDetail.Refresh
         'dtLast = dtNow
         
'         If bUserPressedCancel Then
'            Exit Do
'         End If
         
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
        
        With oRow
         
            
         sThisRSWCAuto = rs.Fields("MCAuto").Value
         
         If sRSWCAuto <> sThisRSWCAuto Then
            'If lRow <> lRowData Then
              'x vbTable.Rows(lRow - 1).range.ParagraphFormat.SpaceAfter = 8
            'End If
         
            'If Not IsNull(rs.Fields("Interval_Top_Depth").Value) Then
               'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
               sTxt = rs.Fields("coreno").Value
               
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
            
            sTxt = Format(cu.getX("tblMcores", "core_depth", rs.Fields("core_depth").Value), "0.0")
            .Cells(2).Range.Text = sTxt
            
         End If
         
         'If Not IsNull(rs.Fields("Lithology_pc").Value) Then
            'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
            'If Not (lRow = lRowData) Then
'               .Cells(2).Range.Text = Format(rs.Fields("Lithology_pc").Value, "0.0")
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
               sTxt = sTxt & UCase(rs.Fields("LithDesc").Value) & ": "
            'End If
            'lBoldLen = Len(sTxt)
            If Not IsNull(rs.Fields("Lithology_pc").Value) Then
               If rs.Fields("Lithology_pc").Value = 0.1 Then
                  sTxt = sTxt & "(Trace) "
               Else
                  sTxt = sTxt & "(" & Format(rs.Fields("Lithology_pc").Value, "0") & "%) "
               End If
            End If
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

        End With
         
        If Not IsNull(rs.Fields("Fluorescence_PC").Value) Then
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
        End If
         sRSWCAuto = sThisRSWCAuto   'rs.Fields("CDAuto").Value
         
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
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub

