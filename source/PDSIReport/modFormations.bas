Attribute VB_Name = "modFormations"
Option Explicit

#If EarlyBind Then
   Public Sub TOP_Formations(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbTable As Word.Table
   Dim vbRange As Word.Range
#Else
   Public Sub TOP_Formations(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim dblDifTVT As Double
Dim lCol As Long
Dim dSumWidth As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("TOP_Formations")
   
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
      If UBound(g_ParentHoles, 2) > 0 Then
         For lvar = 1 To UBound(g_ParentHoles, 2)
            If Not IsNull(g_ParentHoles(2, lvar)) Then
               sParentFilter = sParentFilter _
                  & " OR (Well_Formation_Tops_Table.HoleID = " & SqlChar(g_ParentHoles(1, lvar)) _
                  & " AND (Well_Formation_Tops_Table.Actual_Prognosis_MD <= " & cu.storeY("tblSideTrack", "KO_Depth", g_ParentHoles(2, lvar)) _
                  & "   OR Well_Formation_Tops_Table.Actual_Prognosis_TVD <= " & cu.storeY("tblSideTrack", "KO_Depth", g_ParentHoles(2, lvar)) _
                  & " ) AND Well_Formation_Tops_Table.UserSetID = " & g_UserSet
               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID "
               sParentFilter = sParentFilter & "    AND Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID "

               sParentFilter = sParentFilter & ")"
            End If
         Next
      End If
    
'      sSQL = sSQL & sParentFilter & " ORDER BY Seq"
      
'Just grab everything
'=====================

sSQL = "SELECT Well_Table.Rig_RT_above_Datum, tblSideTrack.WellID, tblSideTrack.HoleID, tblSideTrack.WellType, "
sSQL = sSQL & " tblAdmin.FormationThicknessTVT, Well_Formation_Tops_Table.Seq, Depth_Prognosis_MD,Depth_Prognosis_TVD,Well_Formation_Tops_Table.Actual_Prognosis_MD, "
sSQL = sSQL & " Well_Formation_Tops_Table.Actual_Prognosis_TVD, Well_Formation_Tops_Table.ThicknessTVT, "
sSQL = sSQL & " Well_Formation_Tops_Table.ThicknessMD, Well_Formation_Tops_Table.Comments, LU_Formations.Formation_Name, "
sSQL = sSQL & " LU_UserSet.UserSetName,Picks_Based_On "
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
'sSQL = sSQL & "     tblSideTrack.WellID = " & SqlGUID(g_WellID)
sSQL = sSQL & "     Well_Formation_Tops_Table.HoleID = " & SqlGUID(g_HoleID)
'sSQL = sSQL & " AND LU_UserSet.UserSetName = " & sqlchar("Wellsite Geologists")
sSQL = sSQL & " AND LU_UserSet.UserSetID = " & g_UserSet
'sSQL = sSQL & " AND Actual_Prognosis_MD <> 0"
sSQL = sSQL & sParentFilter
sSQL = sSQL & " ORDER by sidetrack,welltype,Well_Formation_Tops_Table.Seq "
      
      RWEB_Open
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      
'      Set vbRange = vbSection.range
'      vbRange.start = vbRange.End
      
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
   
   
   'Headings
            Set oLayer = oRptObject.CLayers(1)
            'Set vbRange = vbTable.range
            'vbRange.start = vbRange.end
            Set vbRange = vbSection.Range
            vbRange.Start = vbRange.End
            'Set vbTable = vbSection.range.Tables.Add(vbRange, 2, oLayer.CComponents.Count)  '9)
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)  '9)
            lRow = 1 'lRow + 1
            
            
            dSumWidth = 0
            With vbTable.Rows(lRow)
               For lCol = 1 To oLayer.CComponents.Count - 1
                  .Cells(lCol).Width = sngSectionWidth * (oLayer.CComponents(lCol).WidthPct / 100)
                  dSumWidth = dSumWidth + .Cells(lCol).Width
                  
                  '.cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
                  '.cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
                  '.cells(4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
                  '.cells(5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
                  '.cells(6).Width = sngSectionWidth * (oLayer.CComponents(6).WidthPct / 100)
                  '.cells(7).Width = sngSectionWidth * (oLayer.CComponents(7).WidthPct / 100)
                  '.cells(8).Width = sngSectionWidth * (oLayer.CComponents(8).WidthPct / 100)
                  
                  With .Cells(lCol).Borders(wdBorderRight)
                     .Visible = True
                     .LineStyle = wdLineStyleSingle
                     .LineWidth = wdLineWidth050pt
                  End With
               Next
               .Cells(oLayer.CComponents.Count).Width = sngSectionWidth - dSumWidth
            End With
            
            vbTable.Rows.Add
            vbTable.Rows.Add
            
            'vbTable.Rows(lRow).Cells(2).Merge (vbTable.Rows(lRow).Cells(3))
            
            vbTable.Cell(lRow, 5).Merge vbTable.Cell(lRow, 7)
            vbTable.Cell(lRow, 2).Merge vbTable.Cell(lRow, 4)
            vbTable.Rows(lRow).Cells(2).Borders(wdBorderBottom).Visible = True
            vbTable.Rows(lRow).Cells(2).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            vbTable.Rows(lRow).Cells(2).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
            vbTable.Rows(lRow).Cells(3).Borders(wdBorderBottom).Visible = True
            vbTable.Rows(lRow).Cells(3).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            vbTable.Rows(lRow).Cells(3).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
            '.Cell(Row:=1, Column:=1).Merge MergeTo:=.Cell(Row:=1, Column:=2)
            
            
'            vbTable.cell(lRow + 1, 1).Width = vbTable.cell(lRow, 1).Width
'            vbTable.cell(lRow + 1, 2).Width = vbTable.cell(lRow, 2).Width
'            vbTable.cell(lRow + 1, 3).Width = vbTable.cell(lRow, 3).Width
'            vbTable.cell(lRow + 1, 4).Width = vbTable.cell(lRow, 4).Width
'            vbTable.cell(lRow + 1, 5).Width = vbTable.cell(lRow, 5).Width
'            vbTable.cell(lRow + 1, 6).Width = vbTable.cell(lRow, 6).Width
'            vbTable.cell(lRow + 1, 7).Width = vbTable.cell(lRow, 7).Width
'            vbTable.cell(lRow + 1, 8).Width = vbTable.cell(lRow, 8).Width
'            vbTable.cell(lRow + 1, 9).Width = vbTable.cell(lRow, 9).Width
            
            'Border the headers
'            vbRange.start = vbTable.cell(lRow, 1).range.start
'            vbRange.end = vbTable.range.end
'            frmReportGenerate.Border vbRange
            
            frmReportGenerate.DataHeaderText "Formation Name", vbTable.Cell(lRow, 1).Range
            frmReportGenerate.DataHeaderText "Prognosed Depths", vbTable.Cell(lRow, 2).Range
            frmReportGenerate.DataHeaderText "Actual Depths", vbTable.Cell(lRow, 3).Range
            frmReportGenerate.DataHeaderText "Diff.", vbTable.Cell(lRow, 4).Range
            frmReportGenerate.DataHeaderText "Picks", vbTable.Cell(lRow, 5).Range
            
            
            frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
            frmReportGenerate.DataHeaderText "MDRT", vbTable.Cell(lRow + 1, 2).Range
            frmReportGenerate.DataHeaderText "TVDRT", vbTable.Cell(lRow + 1, 3).Range
            frmReportGenerate.DataHeaderText "TVD" & g_ElevationCode, vbTable.Cell(lRow + 1, 4).Range
            
            frmReportGenerate.DataHeaderText "MDRT", vbTable.Cell(lRow + 1, 5).Range
            frmReportGenerate.DataHeaderText "TVDRT", vbTable.Cell(lRow + 1, 6).Range
            frmReportGenerate.DataHeaderText "TVD" & g_ElevationCode, vbTable.Cell(lRow + 1, 7).Range
            
            frmReportGenerate.DataHeaderText "TVT", vbTable.Cell(lRow + 1, 8).Range
            frmReportGenerate.DataHeaderText "Based On", vbTable.Cell(lRow + 1, 9).Range
            
            frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 2, 1).Range
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_MD") & ")", vbTable.Cell(lRow + 2, 2).Range
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_TVD") & ")", vbTable.Cell(lRow + 2, 3).Range
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_TVD") & ")", vbTable.Cell(lRow + 2, 4).Range
            
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_MD") & ")", vbTable.Cell(lRow + 2, 5).Range
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 2, 6).Range
            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.Cell(lRow + 2, 7).Range
            
            If bUseThicknessTVT Then
               frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessTVT") & ")", vbTable.Cell(lRow + 2, 8).Range
            Else
               frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessMD") & ")", vbTable.Cell(lRow + 2, 8).Range
            End If
            frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 2, 9).Range
            
            lRow = lRow + 2
            lRowData = lRow + 1

      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      sCurrHoleID = ""
      
'      lRow = 0
'      lRowData = 0
      
'      Set oLayer = oRptObject.CLayers(1)
      
      'lRow = 4
      If Not (rs.BOF And rs.EOF) Then
         rs.MoveFirst
      Else
         'Create empty row
'         Set vbRange = vbTable.range
'         vbRange.start = vbRange.end
'         Set vbTable = vbSection.range.Tables.Add(vbRange, 1, oLayer.CComponents.Count)   '9)
'
'         'Size the columns
'         vbTable.rows(2).cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
'         vbTable.rows(2).cells(2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
'         vbTable.rows(2).cells(3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
'         vbTable.rows(2).cells(4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
'         vbTable.rows(2).cells(5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
'         vbTable.rows(2).cells(6).Width = sngSectionWidth * (oLayer.CComponents(6).WidthPct / 100)
'         vbTable.rows(2).cells(7).Width = sngSectionWidth * (oLayer.CComponents(7).WidthPct / 100)
'         vbTable.rows(2).cells(8).Width = sngSectionWidth * (oLayer.CComponents(8).WidthPct / 100)
'         vbTable.rows(2).cells(9).Width = sngSectionWidth - vbTable.rows(2).cells(1).Width - vbTable.rows(2).cells(2).Width - vbTable.rows(2).cells(3).Width - vbTable.rows(2).cells(4).Width - vbTable.rows(2).cells(5).Width - vbTable.rows(2).cells(6).Width - vbTable.rows(2).cells(7).Width - vbTable.rows(2).cells(8).Width
         vbTable.Rows.Add
      End If
      Do While Not rs.EOF
         
         'Cancel??
         DoEvents
         If frmReportGenerate.bUserPressedCancel Then
            Exit Do
         End If
         
         If rs.Fields("HoleID").Value <> sCurrHoleID Then
            If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
               vbTable.Rows.Add
               lRow = lRow + 1
               
               If lRow > lRowData Then   'Give extra blank row
                  vbTable.Rows.Add
                  lRow = lRow + 1
               End If
               
               frmReportGenerate.DataHeaderText rs.Fields("WellType").Value, vbTable.Cell(lRow, 1).Range
            End If
            sCurrHoleID = rs.Fields("HoleID").Value
         End If
         
'            If lRowData <> 0 Then
'               Set vbRange = vbTable.range
'               vbRange.start = vbTable.rows(lRowData).range.start
'               vbRange.end = vbTable.range.end
'               frmReportGenerate.Border vbRange
'            End If
'
'            If Not (vbTable Is Nothing) Then
'               Set vbRange = vbTable.range
'               vbRange.start = vbRange.end
'            End If
'            Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
'            lRow = lRow + 1
'            vbTable.cell(lRow + 1, 1).Width = sngSectionWidth
'
'            If Not IsNull(rs.Fields("WellType").Value) Then
'               If UCase(rs.Fields("WellType").Value) <> "MAIN" Then
'                  Set vbRange = vbTable.range
'                  vbRange.start = vbRange.end
'                  Set vbTable = vbSection.range.Tables.Add(vbRange, 1, 1)
'                  lRow = lRow + 1
'                  vbTable.cell(lRow + 1, 1).Width = sngSectionWidth
'
'                  frmReportGenerate.Border vbRange
'                  frmReportGenerate.DataHeaderText rs.Fields("WellType").Value, vbTable.cell(lRow, 1).range
'               End If
'            End If
'
'            sCurrHoleID = rs.Fields("HoleID").Value
'
'            Set vbRange = vbTable.range
'            vbRange.start = vbRange.end
'            Set vbTable = vbSection.range.Tables.Add(vbRange, 2, oLayer.CComponents.Count) '9)
'            lRow = lRow + 1
'
'            Set oLayer = oRptObject.CLayers(1)
'
'            vbTable.cell(lRow, 1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
'            vbTable.cell(lRow, 2).Width = sngSectionWidth * (oLayer.CComponents(2).WidthPct / 100)
'            vbTable.cell(lRow, 3).Width = sngSectionWidth * (oLayer.CComponents(3).WidthPct / 100)
'            vbTable.cell(lRow, 4).Width = sngSectionWidth * (oLayer.CComponents(4).WidthPct / 100)
'            vbTable.cell(lRow, 5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
'            vbTable.cell(lRow, 6).Width = sngSectionWidth * (oLayer.CComponents(6).WidthPct / 100)
'            vbTable.cell(lRow, 7).Width = sngSectionWidth * (oLayer.CComponents(7).WidthPct / 100)
'            vbTable.cell(lRow, 8).Width = sngSectionWidth * (oLayer.CComponents(8).WidthPct / 100)
'            vbTable.cell(lRow, 9).Width = sngSectionWidth - vbTable.cell(lRow, 1).Width - vbTable.cell(lRow, 2).Width - vbTable.cell(lRow, 3).Width - vbTable.cell(lRow, 4).Width - vbTable.cell(lRow, 5).Width - vbTable.cell(lRow, 6).Width - vbTable.cell(lRow, 7).Width - vbTable.cell(lRow, 8).Width
'
'            vbTable.cell(lRow + 1, 1).Width = vbTable.cell(lRow, 1).Width
'            vbTable.cell(lRow + 1, 2).Width = vbTable.cell(lRow, 2).Width
'            vbTable.cell(lRow + 1, 3).Width = vbTable.cell(lRow, 3).Width
'            vbTable.cell(lRow + 1, 4).Width = vbTable.cell(lRow, 4).Width
'            vbTable.cell(lRow + 1, 5).Width = vbTable.cell(lRow, 5).Width
'            vbTable.cell(lRow + 1, 6).Width = vbTable.cell(lRow, 6).Width
'            vbTable.cell(lRow + 1, 7).Width = vbTable.cell(lRow, 7).Width
'            vbTable.cell(lRow + 1, 8).Width = vbTable.cell(lRow, 8).Width
'            vbTable.cell(lRow + 1, 9).Width = vbTable.cell(lRow, 9).Width
'
'            'Border the headers
'            vbRange.start = vbTable.cell(lRow, 1).range.start
'            vbRange.end = vbTable.range.end
'            frmReportGenerate.Border vbRange
'
'            frmReportGenerate.DataHeaderText "Formation Name", vbTable.cell(lRow, 1).range
'            frmReportGenerate.DataHeaderText "MDRT", vbTable.cell(lRow, 2).range
'            frmReportGenerate.DataHeaderText "TVDRT", vbTable.cell(lRow, 3).range
'            frmReportGenerate.DataHeaderText "TVD" & g_ElevationCode, vbTable.cell(lRow, 4).range
'
'            frmReportGenerate.DataHeaderText "MDRT", vbTable.cell(lRow, 5).range
'            frmReportGenerate.DataHeaderText "TVDRT", vbTable.cell(lRow, 6).range
'            frmReportGenerate.DataHeaderText "TVD" & g_ElevationCode, vbTable.cell(lRow, 7).range
'
'            frmReportGenerate.DataHeaderText "Diff. TVT", vbTable.cell(lRow, 8).range
'            frmReportGenerate.DataHeaderText "Comments", vbTable.cell(lRow, 9).range
'
'            frmReportGenerate.DataHeaderText "", vbTable.cell(lRow + 1, 1).range
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_MD") & ")", vbTable.cell(lRow + 1, 2).range
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_TVD") & ")", vbTable.cell(lRow + 1, 3).range
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Depth_Prognosis_TVD") & ")", vbTable.cell(lRow + 1, 4).range
'
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_MD") & ")", vbTable.cell(lRow + 1, 5).range
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.cell(lRow + 1, 6).range
'            frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "Actual_Prognosis_TVD") & ")", vbTable.cell(lRow + 1, 7).range
'
'            If bUseThicknessTVT Then
'               frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessTVT") & ")", vbTable.cell(lRow + 1, 8).range
'            Else
'               frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Formation_Tops_Table", "ThicknessMD") & ")", vbTable.cell(lRow + 1, 8).range
'            End If
'            frmReportGenerate.DataHeaderText "", vbTable.cell(lRow + 1, 9).range
'            lRow = lRow + 1
'
'            lRowData = lRow + 1
'         End If
         
         'Add the data line
         vbTable.Rows.Add

         'Set vbRange = vbTable.range
         'vbRange.start = vbRange.end
         'Set vbTable = vbSection.range.Tables.Add(vbRange, 1, oLayer.CComponents.Count) '9)
         lRow = lRow + 1
         
         'vbTable.cell(lRow, 1).Width = vbTable.cell(lRowData - 1, 1).Width
         'vbTable.cell(lRow, 2).Width = vbTable.cell(lRowData - 1, 2).Width
         'vbTable.cell(lRow, 3).Width = vbTable.cell(lRowData - 1, 3).Width
         'vbTable.cell(lRow, 4).Width = vbTable.cell(lRowData - 1, 4).Width
         'vbTable.cell(lRow, 5).Width = vbTable.cell(lRowData - 1, 5).Width
         'vbTable.cell(lRow, 6).Width = vbTable.cell(lRowData - 1, 6).Width
         'vbTable.cell(lRow, 7).Width = vbTable.cell(lRowData - 1, 7).Width
         'vbTable.cell(lRow, 8).Width = vbTable.cell(lRowData - 1, 8).Width
         'vbTable.cell(lRow, 9).Width = vbTable.cell(lRowData - 1, 9).Width
         
         If Not IsNull(rs.Fields("Formation_Name").Value) Then
            frmReportGenerate.DataValueText rs.Fields("Formation_Name").Value, vbTable.Cell(lRow, 1).Range
         End If
         
         If Not IsNull(rs.Fields("Depth_Prognosis_MD").Value) Then
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", rs.Fields("Depth_Prognosis_MD").Value), "0.0"), vbTable.Cell(lRow, 2).Range
            vbTable.Cell(lRow, 2).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         End If
         If Not IsNull(rs.Fields("Depth_Prognosis_TVD").Value) Then
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", rs.Fields("Depth_Prognosis_TVD").Value), "0.0"), vbTable.Cell(lRow, 3).Range
            vbTable.Cell(lRow, 3).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         End If
         If Not IsNull(rs.Fields("Depth_Prognosis_TVD").Value) Then '-sRigRTAboveDatum
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", rs.Fields("Depth_Prognosis_TVD").Value) - sRigRTAboveDatum, "0.0"), vbTable.Cell(lRow, 4).Range
            vbTable.Cell(lRow, 4).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         End If
         
         If Not IsNull(rs.Fields("Actual_Prognosis_MD").Value) Then
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs.Fields("Actual_Prognosis_MD").Value), "0.0"), vbTable.Cell(lRow, 5).Range
            vbTable.Cell(lRow, 5).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value), "0.0"), vbTable.Cell(lRow, 6).Range
            vbTable.Cell(lRow, 6).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         End If
         If Not IsNull(rs.Fields("Actual_Prognosis_TVD").Value) Then '-sRigRTAboveDatum
            frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value) - sRigRTAboveDatum, "0.0"), vbTable.Cell(lRow, 7).Range
            vbTable.Cell(lRow, 7).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
         End If
         
         'If bUseThicknessTVT Then
         '   If Not IsNull(rs.Fields("ThicknessTVT").Value) Then
         '      frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessTVT", rs.Fields("ThicknessTVT").Value), "0.0"), vbTable.cell(lRow, 8).range
         '      vbTable.cell(lRow, 8).range.Paragraphs(1).Alignment = wdAlignParagraphRight
         '   Else
         '      frmReportGenerate.DataValueText "-", vbTable.cell(lRow, 8).range
         '   End If
         'Else
         '   If Not IsNull(rs.Fields("ThicknessMD").Value) Then
         '      frmReportGenerate.DataValueText Format(cu.getX("Well_Formation_Tops_Table", "ThicknessMD", rs.Fields("ThicknessMD").Value), "0.0"), vbTable.cell(lRow, 8).range
         '      vbTable.cell(lRow, 8).range.Paragraphs(1).Alignment = wdAlignParagraphRight
         '   Else
         '      frmReportGenerate.DataValueText "-", vbTable.cell(lRow, 8).range
         '   End If
         'End If
         If IsNull(rs.Fields("Depth_Prognosis_TVD").Value) Or (IsNull(rs.Fields("Actual_Prognosis_TVD").Value)) Then '-sRigRTAboveDatum
            frmReportGenerate.DataValueText "-", vbTable.Cell(lRow, 8).Range
         Else
            dblDifTVT = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", rs.Fields("Depth_Prognosis_TVD").Value)
            dblDifTVT = dblDifTVT - cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs.Fields("Actual_Prognosis_TVD").Value)
            If dblDifTVT > 0 Then
               frmReportGenerate.DataValueText Format(dblDifTVT, "0.0") & " H", vbTable.Cell(lRow, 8).Range
            Else
               frmReportGenerate.DataValueText Format(Abs(dblDifTVT), "0.0") & " L", vbTable.Cell(lRow, 8).Range
            End If
            vbTable.Cell(lRow, 8).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
         End If
         
         If Not IsNull(rs.Fields("Picks_Based_On").Value) Then
            frmReportGenerate.DataValueText rs.Fields("Picks_Based_On").Value, vbTable.Cell(lRow, 9).Range
         Else
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 9).Range
         End If
         
         rs.MoveNext
         'lRow = lRow + 1
      Loop
      
'      If lRowData <> 0 Then
'         Set vbRange = vbTable.range
'         vbRange.start = vbTable.rows(lRowData).range.start
'         vbRange.end = vbTable.range.end
'         frmReportGenerate.Border vbRange
'      End If
      
   'Border the Header
   vbRange.Start = vbTable.Rows(lRowData - 3).Cells(1).Range.Start
   'vbRange.start = vbTable.Rows(lRowData - 2).Cells(1).Range.start
   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   frmReportGenerate.Border vbRange

   'Carry headings across pages
   vbTable.Rows(lRowData - 3).HeadingFormat = True
   vbTable.Rows(lRowData - 2).HeadingFormat = True
   vbTable.Rows(lRowData - 1).HeadingFormat = True
   
   'Border the data
   vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
   vbRange.End = vbTable.Range.End
   frmReportGenerate.Border vbRange
   
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   Resume
End Sub



#If EarlyBind Then
Public Sub Top_Header(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
   Dim oInlineShape As Word.InlineShape
#Else
   Public Sub Top_Header(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
   Dim oInlineShape As Object
#End If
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("Top_Header")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
 
   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = "SELECT Well,Permit,Water_Depth,Rig_RT_Above_Datum, "
         sSQL = sSQL & " Licence_Number,OffShore, "
         sSQL = sSQL & " Well_Table.Field,Well_Table.Primary_Objective, "
         sSQL = sSQL & " Permanent_Datum,GL_Elevation,WEAuto, WellType "

         sSQL = sSQL & " FROM  Well_Table, tblSideTrack "
         sSQL = sSQL & " WHERE HoleID = " & SqlGUID(g_HoleID)
         sSQL = sSQL & " AND Well_Table.Seq = tblSideTrack.WellID (+) "
      Else
         sSQL = "SELECT Well,Permit,Water_Depth,Rig_RT_Above_Datum," _
            & " Licence_Number,OffShore, " _
            & " Well_Table.Field,Well_Table.Primary_Objective, "
         sSQL = sSQL & " Permanent_Datum,GL_Elevation,WEAuto, WellType "
         'sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) " _
            & " WHERE Seq = " & SqlGUID(g_WellID)
         sSQL = sSQL & " FROM  (Well_Table LEFT OUTER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID) "
         sSQL = sSQL & " WHERE HoleID = " & SqlGUID(g_HoleID)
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
      frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Well Name:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Licence / Permit:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Permanent Datum:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Water Depth:", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Primary Objective(s):", vbTable.Cell(lRowData + 4, 1).Range
      
      frmReportGenerate.DataHeaderText "Date:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Field:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Rig RT - Datum:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "GL Elevation:", vbTable.Cell(lRowData + 3, 3).Range
      
      'Well Name
      If Not IsNull(rsWell.Fields("Well").Value) Then
         sTxt = rsWell.Fields("Well").Value
         If Not IsNull(rsWell.Fields("WellType").Value) Then
            If (StrComp(rsWell.Fields("WellType").Value, "Main", vbTextCompare) <> 0) Then
               sTxt = sTxt & " " & rsWell.Fields("WellType").Value
            End If
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData, 2).Range
      End If
      
      If Not IsNull(rsWell.Fields("Licence_Number").Value) Then
         frmReportGenerate.DataValueText rsWell.Fields("Licence_Number").Value, vbTable.Cell(lRowData + 1, 2).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 1, 2).Range
      End If
      
      
      'Print Date
      frmReportGenerate.DataValueText Format$(Date, "dd-Mmm-yyyy"), vbTable.Cell(lRowData, 4).Range
      
      'Permanent Datum
      If Not IsNull(rsWell.Fields("WEAuto").Value) Then
         frmReportGenerate.DataValueText frmReportGenerate.GetElevation(rsWell.Fields("WEAuto").Value), vbTable.Cell(lRowData + 2, 2).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 2, 2).Range
      End If
      'Field
      If Not IsNull(rsWell.Fields("Field").Value) Then
         sTxt = rsWell.Fields("Field").Value
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 1, 4).Range
      End If
      'Rig RT - Datum
      If Not IsNull(rsWell.Fields("Rig_RT_above_Datum").Value) Then
         sRigRTAboveDatum = cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell.Fields("Rig_RT_above_Datum").Value)
         sTxt = Format(sRigRTAboveDatum, "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Rig_RT_above_Datum") & ")"
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 2, 4).Range
      End If
      'Water Depth
      If Not IsNull(rsWell.Fields("Water_Depth").Value) Then
         sTxt = Format(cu.getX("Well_Table", "Water_Depth", rsWell.Fields("Water_Depth").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "Water_Depth") & ")"
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 3, 2).Range
      End If
      'GL Elevation
      If Not IsNull(rsWell.Fields("GL_Elevation").Value) Then
         sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("GL_Elevation").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label("Well_Table", "GL_Elevation") & ")"
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 3, 4).Range
      End If
      
      'Primary Objective
      If Not IsNull(rsWell.Fields("Primary_Objective").Value) Then
         sTxt = rsWell.Fields("Primary_Objective").Value
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      Else
         frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 4, 2).Range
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

