Attribute VB_Name = "modUnit"
Option Explicit


#If EarlyBind Then
   Public Sub UNIT_Category(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub UNIT_Category(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim lRowData As Long, lRowDataStart As Long

Dim cu As PDSIUOM.uom
Dim sngRowWidth As Single
Dim sCurUnit As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("UNIT_Category")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Unit_Cat_Name,SI_Flag,Unit_Name,Unit_LongName "
   sSQL = sSQL & " FROM LU_Unit_Categories, LU_Units "
   sSQL = sSQL & " WHERE LU_Units.Unit_Cat_Id = LU_Unit_Categories.Unit_Cat_Id "
   sSQL = sSQL & " ORDER BY Unit_Cat_Name ASC, SI_Flag DESC, Unit_Name ASC "
   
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
   frmReportGenerate.DataHeaderText "Category", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "SI Flag", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Unit Name", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Long Unit Name", vbTable.Cell(lRow, 4).Range
   
   With vbTable
      .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      .Cell(lRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      vbTable.Cell(lRow, 2).LeftPadding = 0
      vbTable.Cell(lRow, 2).RightPadding = 0
   End With
   
   lRowData = 0
   lRowDataStart = 0
   
   sCurUnit = ""
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         lRowDataStart = lRowData
         
         For lCol = 1 To 4
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            If lCol <> 2 Then
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            Else
               vbTable.Cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            End If
               
            vbTable.Cell(lRow, 2).LeftPadding = 0
            vbTable.Cell(lRow, 2).RightPadding = 0

         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("Unit_Cat_Name").Value) Then
         If sCurUnit <> rs.Fields("Unit_Cat_Name").Value Then
            
            vbTable.Rows.Add
            lRow = lRow + 1
            
            If sCurUnit <> "" Then
               vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
               vbRange.End = vbTable.Rows(lRow - 2).Range.End
               frmReportGenerate.Border vbRange
            End If
            
            lRowDataStart = lRow
            
            sCurUnit = rs.Fields("Unit_Cat_Name").Value
            sTxt = sCurUnit
            
            Set oRow = vbTable.Rows(lRow)
            oRow.Cells(1).Range.Text = sTxt
         End If
      End If
      
      If Not IsNull(rs.Fields("SI_Flag").Value) Then
         If rs.Fields("SI_Flag").Value <> 0 Then
            sTxt = "Yes"
            oRow.Cells(2).Range.Text = sTxt
         End If
      End If
      
      If Not IsNull(rs.Fields("Unit_Name").Value) Then
         sTxt = rs.Fields("Unit_Name").Value
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Unit_LongName").Value) Then
         sTxt = rs.Fields("Unit_LongName").Value
         oRow.Cells(4).Range.Text = sTxt
      End If
      
      rs.MoveNext
   Loop
   
   'vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
   'vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   'frmReportGenerate.Border vbRange
   

   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange

'      vbRange.Start = vbTable.Rows(lRowData - 1).Cells(1).range.Start
'      vbRange.end = vbTable.Rows(lRowData - 1).range.end
'      frmReportGenerate.Border vbRange
'
'      'Border the data
'      vbRange.Start = vbTable.Rows(lRowData).Cells(1).range.Start
'      vbRange.end = vbTable.range.end
'      frmReportGenerate.Border vbRange
'   Else
   End If
   
   'Border the Header
   vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
   vbRange.End = vbTable.Rows(1).Range.End
   frmReportGenerate.Border vbRange
   
   vbTable.Rows(1).HeadingFormat = True
   If lRow > 1 Then
      On Error Resume Next 'Just in case
      vbTable.Rows(2).HeadingFormat = True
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
   Public Sub UNIT_Selection(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub UNIT_Selection(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim lRowData As Long, lRowDataStart As Long

Dim cu As PDSIUOM.uom
Dim sngRowWidth As Single
Dim sCurTable As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("UNIT_Selected")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Cat.Unit_Cat_Name,Conv.TableName,Conv.FieldName,"
   sSQL = sSQL & "     UMet.Unit_Name MetricUnit,UImp.Unit_Name ImperialUnit,UAPI.Unit_Name APIUnit, "
   sSQL = sSQL & "     UCust.Unit_Name CustomUnit,USI.Unit_Name InternalUnit "
   sSQL = sSQL & " FROM LU_Unit_Categories Cat, tbl_Unit_Conversions Conv,LU_Units UMet,LU_Units UImp,LU_Units UAPI,LU_Units UCust,LU_Units USI "
   sSQL = sSQL & " WHERE Cat.Unit_Cat_Id = Conv.Unit_Cat_Id "
   sSQL = sSQL & " AND Conv.MetricUnits_Id = UMet.LU_Id "
   sSQL = sSQL & " AND Conv.ImperialUnits_Id = UImp.LU_Id "
   sSQL = sSQL & " AND Conv.API_Units_Id = UAPI.LU_Id "
   sSQL = sSQL & " AND Conv.CustomUnits_Id = UCust.LU_Id "
   sSQL = sSQL & " AND Conv.InternalUnits_Id = USI.LU_Id "
   sSQL = sSQL & " ORDER BY Conv.TableName ASC"
   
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
   frmReportGenerate.DataHeaderText "Field Name", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Category Name", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Internal Units (SI)", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Metric Units", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Imperial Units", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "API Units", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Custom Units", vbTable.Cell(lRow, 7).Range
   
   With vbTable
      .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      '.cell(lRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      'vbTable.cell(lRow, 2).LeftPadding = 0
      'vbTable.cell(lRow, 2).RightPadding = 0
   End With
   
   lRowData = 0
   lRowDataStart = 0
   
   sCurTable = ""
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         lRowDataStart = lRowData
         
         For lCol = 1 To 7
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'If lCol <> 2 Then
            '   vbTable.cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
            'Else
            '   vbTable.cell(lRow, lCol).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            'End If
            '
            'vbTable.cell(lRow, 2).LeftPadding = 0
            'vbTable.cell(lRow, 2).RightPadding = 0
         Next
      
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("TableName").Value) Then
         If sCurTable <> rs.Fields("TableName").Value Then
            
            vbTable.Rows.Add
            lRow = lRow + 1
            
            If sCurTable <> "" Then
               vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
               vbRange.End = vbTable.Rows(lRow - 2).Range.End
               frmReportGenerate.Border vbRange
            End If
            
            lRowDataStart = lRow
            
            sCurTable = rs.Fields("TableName").Value
            sTxt = sCurTable
            
            vbTable.Rows.Add
            lRow = lRow + 1
            
            Set oRow = vbTable.Rows(lRow - 1)
            oRow.Cells.Merge
            'oRow.Cells(1).range.Text = sTxt
            frmReportGenerate.DataHeaderText sTxt, oRow.Cells(1).Range 'vbTable.cell(lRow, 1).range
            
            Set oRow = vbTable.Rows(lRow)
         
         End If
      End If
      
      If Not IsNull(rs.Fields("FieldName").Value) Then
         sTxt = rs.Fields("FieldName").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Unit_Cat_Name").Value) Then
         sTxt = rs.Fields("Unit_Cat_Name").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("InternalUnit").Value) Then
         sTxt = rs.Fields("InternalUnit").Value
         oRow.Cells(3).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("MetricUnit").Value) Then
         sTxt = rs.Fields("MetricUnit").Value
         oRow.Cells(4).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("ImperialUnit").Value) Then
         sTxt = rs.Fields("ImperialUnit").Value
         oRow.Cells(5).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("APIUnit").Value) Then
         sTxt = rs.Fields("APIUnit").Value
         oRow.Cells(6).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("CustomUnit").Value) Then
         sTxt = rs.Fields("CustomUnit").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
      
      rs.MoveNext
   Loop
   
   'vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
   'vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   'frmReportGenerate.Border vbRange
   

   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowDataStart).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange

'      vbRange.Start = vbTable.Rows(lRowData - 1).Cells(1).range.Start
'      vbRange.end = vbTable.Rows(lRowData - 1).range.end
'      frmReportGenerate.Border vbRange
'
'      'Border the data
'      vbRange.Start = vbTable.Rows(lRowData).Cells(1).range.Start
'      vbRange.end = vbTable.range.end
'      frmReportGenerate.Border vbRange
'   Else
   End If
   
   'Border the Header
   vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
   vbRange.End = vbTable.Rows(1).Range.End
   frmReportGenerate.Border vbRange
   
   vbTable.Rows(1).HeadingFormat = True
   If lRow > 1 Then
      On Error Resume Next 'Just in case
      vbTable.Rows(2).HeadingFormat = True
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

