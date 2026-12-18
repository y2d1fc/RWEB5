Attribute VB_Name = "modDGR"
Option Explicit


#If EarlyBind Then
   Public Sub DGR_FieldSection(sSection As String, sField As String, vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub DGR_FieldSection(sSection As String, sField As String, vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects(sSection) '"DGR_Operations"
   
   sSQL = " SELECT " & sField 'H24_Summary "
   sSQL = sSQL & " FROM Morning_Report_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
      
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
   
   rs.MoveFirst
   
   sTxt = ""
   If Not IsNull(rs.Fields(sField).Value) Then
      sTxt = rs.Fields(sField).Value
   End If
   
   If Len(Trim$(sTxt)) = 0 Then
      frmReportGenerate.NoDataAvailable vbSection, sngSectionWidth
      GoTo exit_sub
   End If
   
   Set vbRange = vbSection.Range
   vbRange.Start = vbRange.End
   
   Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
   lRow = 1
   
   Set oLayer = oRptObject.CLayers(1)
   
   With vbTable.Rows(lRow)
      .Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
   End With
   
   vbTable.Cell(lRow, 1).Select
   
   Set vbRange = vbTable.Rows(lRow).Range
   vbRange.End = vbTable.Rows(lRow).Range.End
   
   lRowData = lRow
   'If Not (rs.BOF And rs.EOF) Then
      
      Set oRow = vbTable.Rows(lRow)
      
      'frmReportGenerate.DataValueText "", oRow.Cells(1).range
      frmReportGenerate.DataValueText sTxt, oRow.Cells(1).Range
   
      'sTxt = ""
      'If Not IsNull(rs.Fields(sField).Value) Then
      '   sTxt = rs.Fields(sField).Value
      '   oRow.Cells(1).range.Text = sTxt
      'End If
      
      DoEvents
   'End If
   
'   If bUserPressedCancel Then
'      GoTo exit_sub
'   End If
   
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
   Public Sub DGR_IntervalLithology(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   'Dim oRow As Word.Row
#Else
   Public Sub DGR_IntervalLithology(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sTVDTxt As String
Dim lRowData As Long
Dim cu As PDSIUOM.uom
Dim sUnitTbl As String
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double
Dim sROPMin As Double, sROPMax As Double, sROPAvg As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_Lithology")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Top_Depth, Bottom_Depth, ROP_Min, ROP_Max, ROP_Average, Descriptions, Comments, Top_Depth_TVD, Bottom_Depth_TVD"
   sSQL = sSQL & " FROM Interval_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
   sSQL = sSQL & " ORDER BY Interval_Table.Top_Depth"

      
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
   
   Do While Not rs.EOF
      
      If Not (vbTable Is Nothing) Then
         frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
         ReleaseObject vbTable
      End If
      
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
      
      lRow = 0
      lRowData = 1
      'lCols = oRptObject.CLayers(1).CComponents.Count
      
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
      frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "ROP (Range)", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "Av. ROP", vbTable.Cell(lRow + 2, 1).Range
      'ROP_Min, ROP_Max, ROP_Average,
      
      'Interval Depth
      sTxt = ""
      sTVDTxt = ""
      sTopDepth = cu.getX(sUnitTbl, "Top_Depth", rs.Fields("Top_Depth").Value)
      sBottomDepth = cu.getX(sUnitTbl, "Bottom_Depth", rs.Fields("Bottom_Depth").Value)
      sTxt = Format(sTopDepth, "0.0") & " to " & Format(sBottomDepth, "0.0") & " " & cu.Label & " MDRT"
         
         'Interval Depth TVDSS
         If Not IsNull(rs.Fields("Top_Depth_TVD").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Top_Depth_TVD", rs.Fields("Top_Depth_TVD").Value)
            sTVDTxt = Format(-sTopDepth, "0.0")
         End If
         If Not IsNull(rs.Fields("Bottom_Depth_TVD").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Bottom_Depth_TVD", rs.Fields("Bottom_Depth_TVD").Value)
            If sTVDTxt <> "" Then
               sTVDTxt = sTVDTxt & " to "
            End If
            sTVDTxt = sTVDTxt & Format(-sBottomDepth, "0.0")
         End If
         If sTVDTxt <> "" Then
            sTVDTxt = "   (" & sTVDTxt & " " & cu.Label & " TVD" & g_ElevationCode & ")"
         End If
         
      sTxt = sTxt & sTVDTxt
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
      'ROP Min & Max
      sTxt = ""
      If Not IsNull(rs.Fields("ROP_Min").Value) Or Not IsNull(rs.Fields("ROP_Max").Value) Then
         If Not IsNull(rs.Fields("ROP_Min").Value) Then
            sROPMin = cu.getX(sUnitTbl, "ROP_Min", rs.Fields("ROP_Min").Value)
            sTxt = Format(sROPMin, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & " to "
         If Not IsNull(rs.Fields("ROP_Max").Value) Then
            sROPMax = cu.getX(sUnitTbl, "ROP_Max", rs.Fields("ROP_Max").Value)
            sTxt = sTxt & Format(sROPMax, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "ROP_Min")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 1, 2).Range
   
      sTxt = ""
      If Not IsNull(rs.Fields("ROP_Average").Value) Then
         sROPAvg = cu.getX(sUnitTbl, "ROP_Average", rs.Fields("ROP_Average").Value)
         sTxt = Format(sROPAvg, "0.0") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 2, 2).Range
   
      sTxt = ""
      If Not IsNull(rs.Fields("Descriptions").Value) Then
         sTxt = rs.Fields("Descriptions").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow + 3, 1).Range
   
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
   Public Sub DGR_Fluorescence(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   'Dim oRow As Word.Row
#Else
   Public Sub DGR_Fluorescence(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_Fluorescence")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Top_Depth,Bottom_Depth,Percent_Range,Shows"
   sSQL = sSQL & " FROM MR_Shows_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
   sSQL = sSQL & " ORDER BY Top_Depth"

      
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
   Public Sub DGR_GasSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub DGR_GasSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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


   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_GasSummary")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Gas_Type,Gas_Top_Depth,Gas_Bottom_Depth,Total_Gas,C1,C2,C3,iC4,nC4,iC5,nC5"
   sSQL = sSQL & " FROM Gas_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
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
                  vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
               End If
            Next
         Next
      
         lRow = 1
         frmReportGenerate.DataHeaderText frmReportGenerate.GetGasType(sGasType), vbTable.Cell(lRow, 1).Range
         
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "Total Gas", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "C1", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "C2", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "C3", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "iC4", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "nC4", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "iC5", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "nC5", vbTable.Cell(lRow, 9).Range
         
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 9 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
            
         
         vbTable.Rows.Add
         lRow = lRow + 1
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Gas_Top_Depth") & " MDRT)", vbTable.cell(lRow, 1).range
         vbTable.Cell(lRow, 1).Range.Text = "(" & cu.Label(sUnitTbl, "Gas_Top_Depth") & " MDRT)"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Total_Gas") & ")", vbTable.cell(lRow, 2).range
         vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "Total_Gas") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C1") & ")", vbTable.cell(lRow, 3).range
         vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "C1") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C2") & ")", vbTable.cell(lRow, 4).range
         vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "C2") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C3") & ")", vbTable.cell(lRow, 5).range
         vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "C3") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC4") & ")", vbTable.cell(lRow, 6).range
         vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "iC4") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC4") & ")", vbTable.cell(lRow, 7).range
         vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "nC4") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC5") & ")", vbTable.cell(lRow, 8).range
         vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label(sUnitTbl, "iC5") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC5") & ")", vbTable.cell(lRow, 9).range
         vbTable.Cell(lRow, 9).Range.Text = "(" & cu.Label(sUnitTbl, "nC5") & ")"
         'vbTable.rows(lRow).range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         vbTable.Rows.Add
         lRow = lRow + 1
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 9).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      Else
         vbTable.Rows.Add
         lRow = lRow + 1
      End If
      
      Set oRow = vbTable.Rows(lRow)
   
      If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Or Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Gas_Top_Depth", rs.Fields("Gas_Top_Depth").Value)
            sTxt = Format(sTopDepth, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & " - "
         If Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Gas_Bottom_Depth", rs.Fields("Gas_Bottom_Depth").Value)
            sTxt = sTxt & Format(sBottomDepth, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) And Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            If rs.Fields("Gas_Top_Depth").Value = rs.Fields("Gas_Bottom_Depth").Value Then
               sTxt = Format(sTopDepth, "0.0")
            End If
         End If
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Total_Gas").Value) Then
         dTotalGas = cu.getX(sUnitTbl, "Total_Gas", rs.Fields("Total_Gas").Value)
         If StrComp(cu.Label, "Units", vbTextCompare) = 0 Then
            sTxt = Format(dTotalGas, "0.0")
         Else
            sTxt = Format(dTotalGas, "0.00")
         End If
         oRow.Cells(2).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("C1").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "C1", rs.Fields("C1").Value), "0")
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("C2").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "C2", rs.Fields("C2").Value), "0")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("C3").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "C3", rs.Fields("C3").Value), "0")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("iC4").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "iC4", rs.Fields("iC4").Value), "0")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("nC4").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "nC4", rs.Fields("nC4").Value), "0")
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("iC5").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "iC5", rs.Fields("iC5").Value), "0")
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("nC5").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "nC5", rs.Fields("nC5").Value), "0")
         oRow.Cells(9).Range.Text = sTxt
      End If
   
      rs.MoveNext
   Loop
   
   If Not (vbTable Is Nothing) Then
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
   Public Sub DGR_GasSummaryRanged(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub DGR_GasSummaryRanged(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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


   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_GasSummaryRanged")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Gas_Type,Gas_Top_Depth,Gas_Bottom_Depth,Total_Gas,C1,C2,C3,iC4,nC4,iC5,nC5,"
   sSQL = sSQL & " MinGas,MaxGas,MinC1,MaxC1,MinC2,MaxC2,MinC3,MaxC3, "
   sSQL = sSQL & " Min_iC4,Max_iC4,Min_nC4,Max_nC4,Min_iC5,Max_iC5,Min_nC5,Max_nC5"
   sSQL = sSQL & " FROM Gas_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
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
                  vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
               End If
            Next
         Next
      
         lRow = 1
         frmReportGenerate.DataHeaderText frmReportGenerate.GetGasType(sGasType), vbTable.Cell(lRow, 1).Range
         
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataHeaderText "Total Gas", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataHeaderText "C1", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataHeaderText "C2", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataHeaderText "C3", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataHeaderText "iC4", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataHeaderText "nC4", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataHeaderText "iC5", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataHeaderText "nC5", vbTable.Cell(lRow, 9).Range
         
         With vbTable
            .Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            
            With .Cell(lRow, 1)
               '.LeftPadding = 0
               '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
            End With
            
            For lCol = 2 To 9 'lCols - 1
               With .Cell(lRow, lCol)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
            Next lCol
            
         End With
            
         
         vbTable.Rows.Add
         lRow = lRow + 1
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Gas_Top_Depth") & " MDRT)", vbTable.cell(lRow, 1).range
         vbTable.Cell(lRow, 1).Range.Text = "(" & cu.Label(sUnitTbl, "Gas_Top_Depth") & " MDRT)"
         
         If sGasType = "BG" Then
            'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "MinGas") & ")", vbTable.cell(lRow, 2).range
            vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "MinGas") & ")"
         Else
            'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Total_Gas") & ")", vbTable.cell(lRow, 2).range
            vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "Total_Gas") & ")"
         End If
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C1") & ")", vbTable.cell(lRow, 3).range
         vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "C1") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C2") & ")", vbTable.cell(lRow, 4).range
         vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "C2") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "C3") & ")", vbTable.cell(lRow, 5).range
         vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "C3") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC4") & ")", vbTable.cell(lRow, 6).range
         vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "iC4") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC4") & ")", vbTable.cell(lRow, 7).range
         vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "nC4") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "iC5") & ")", vbTable.cell(lRow, 8).range
         vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label(sUnitTbl, "iC5") & ")"
         'frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "nC5") & ")", vbTable.cell(lRow, 9).range
         vbTable.Cell(lRow, 9).Range.Text = "(" & cu.Label(sUnitTbl, "nC5") & ")"
         'vbTable.rows(lRow).range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         vbTable.Rows.Add
         lRow = lRow + 1
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 8).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 9).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      Else
         vbTable.Rows.Add
         lRow = lRow + 1
      End If
      
      Set oRow = vbTable.Rows(lRow)
   
      If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Or Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Gas_Top_Depth", rs.Fields("Gas_Top_Depth").Value)
            sTxt = Format(sTopDepth, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & "-"
         If Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Gas_Bottom_Depth", rs.Fields("Gas_Bottom_Depth").Value)
            sTxt = sTxt & Format(sBottomDepth, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         If Not IsNull(rs.Fields("Gas_Top_Depth").Value) And Not IsNull(rs.Fields("Gas_Bottom_Depth").Value) Then
            If (rs.Fields("Gas_Top_Depth").Value) = (rs.Fields("Gas_Bottom_Depth").Value) Then
               sTxt = Format(sTopDepth, "0.0")
            End If
         End If
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      'Add detailed ranges for Background Gas
      If sGasType = "BG" Then
         If Not IsNull(rs.Fields("MinGas").Value) Or Not IsNull(rs.Fields("MaxGas").Value) Then
            If Not IsNull(rs.Fields("MinGas").Value) Then
               If StrComp(cu.Label(sUnitTbl, "MinGas"), "Units", vbTextCompare) = 0 Then
                  sTxt = Format(cu.getX(sUnitTbl, "MinGas", rs.Fields("MinGas").Value), "0.0")
               Else
                  sTxt = Format(cu.getX(sUnitTbl, "MinGas", rs.Fields("MinGas").Value), "0.00")
               End If
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("MaxGas").Value) Then
               If StrComp(cu.Label(sUnitTbl, "MaxGas"), "Units", vbTextCompare) = 0 Then
                  sTxt = sTxt & Format(cu.getX(sUnitTbl, "MaxGas", rs.Fields("MaxGas").Value), "0.0")
               Else
                  sTxt = sTxt & Format(cu.getX(sUnitTbl, "MaxGas", rs.Fields("MaxGas").Value), "0.00")
               End If
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(2).Range.Text = sTxt
         End If
   
         If Not IsNull(rs.Fields("MinC1").Value) Or Not IsNull(rs.Fields("MaxC1").Value) Then
            If Not IsNull(rs.Fields("MinC1").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "MinC1", rs.Fields("MinC1").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("MaxC1").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "MaxC1", rs.Fields("MaxC1").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(3).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("MinC2").Value) Or Not IsNull(rs.Fields("MaxC2").Value) Then
            If Not IsNull(rs.Fields("MinC2").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "MinC2", rs.Fields("MinC2").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("MaxC2").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "MaxC2", rs.Fields("MaxC2").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(4).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("MinC3").Value) Or Not IsNull(rs.Fields("MaxC3").Value) Then
            If Not IsNull(rs.Fields("MinC3").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "MinC3", rs.Fields("MinC3").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("MaxC3").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "MaxC3", rs.Fields("MaxC3").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(5).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("Min_iC4").Value) Or Not IsNull(rs.Fields("Max_iC4").Value) Then
            If Not IsNull(rs.Fields("Min_iC4").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Min_iC4", rs.Fields("Min_iC4").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("Max_iC4").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "Max_iC4", rs.Fields("Max_iC4").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(6).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("Min_nC4").Value) Or Not IsNull(rs.Fields("Max_nC4").Value) Then
            If Not IsNull(rs.Fields("Min_nC4").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Min_nC4", rs.Fields("Min_nC4").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("Max_nC4").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "Max_nC4", rs.Fields("Max_nC4").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(7).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("Min_iC5").Value) Or Not IsNull(rs.Fields("Max_iC5").Value) Then
            If Not IsNull(rs.Fields("Min_iC5").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Min_iC5", rs.Fields("Min_iC5").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("Max_iC5").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "Max_iC5", rs.Fields("Max_iC5").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(8).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("Min_nC5").Value) Or Not IsNull(rs.Fields("Max_nC5").Value) Then
            If Not IsNull(rs.Fields("Min_nC5").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Min_nC5", rs.Fields("Min_nC5").Value), "0")
            Else
               sTxt = "?"
            End If
            sTxt = sTxt & "-"
            If Not IsNull(rs.Fields("Max_nC5").Value) Then
               sTxt = sTxt & Format(cu.getX(sUnitTbl, "Max_nC5", rs.Fields("Max_nC5").Value), "0")
            Else
               sTxt = sTxt & "?"
            End If
            oRow.Cells(9).Range.Text = sTxt
         End If
     
      Else
         If Not IsNull(rs.Fields("Total_Gas").Value) Then
            dTotalGas = cu.getX(sUnitTbl, "Total_Gas", rs.Fields("Total_Gas").Value)
            If StrComp(cu.Label, "Units", vbTextCompare) = 0 Then
               sTxt = Format(dTotalGas, "0")
            Else
               sTxt = Format(dTotalGas, "0.0")
            End If
            oRow.Cells(2).Range.Text = sTxt
         End If
   
         If Not IsNull(rs.Fields("C1").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "C1", rs.Fields("C1").Value), "0")
            oRow.Cells(3).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("C2").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "C2", rs.Fields("C2").Value), "0")
            oRow.Cells(4).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("C3").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "C3", rs.Fields("C3").Value), "0")
            oRow.Cells(5).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("iC4").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "iC4", rs.Fields("iC4").Value), "0")
            oRow.Cells(6).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("nC4").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "nC4", rs.Fields("nC4").Value), "0")
            oRow.Cells(7).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("iC5").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "iC5", rs.Fields("iC5").Value), "0")
            oRow.Cells(8).Range.Text = sTxt
         End If
      
         If Not IsNull(rs.Fields("nC5").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "nC5", rs.Fields("nC5").Value), "0")
            oRow.Cells(9).Range.Text = sTxt
         End If
      End If
      
      rs.MoveNext
   Loop
   
   If Not (vbTable Is Nothing) Then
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
   Public Sub DGR_Calcimetry(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub DGR_Calcimetry(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_Calcimetry")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT Top_Depth,Bottom_Depth,Calcite,Dolomite"
   sSQL = sSQL & " FROM MR_Calcimetry_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)
   sSQL = sSQL & " ORDER BY Top_Depth"

      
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
   
   sUnitTbl = "MR_Calcimetry_Table"
   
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
   frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Calcite Range", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Dolomite Range", vbTable.Cell(lRow, 3).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
   vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
   
   vbTable.Rows.Add
   lRow = lRow + 1
   vbTable.Cell(lRow, 1).Range.Text = "(" & cu.Label(sUnitTbl, "Top_Depth") & " MDRT)"
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      sTxt = ""
      If Not IsNull(rs.Fields("Top_Depth").Value) Or Not IsNull(rs.Fields("Bottom_Depth").Value) Then
         If Not IsNull(rs.Fields("Top_Depth").Value) Then
            sTopDepth = cu.getX(sUnitTbl, "Top_Depth", rs.Fields("Top_Depth").Value)
            sTxt = Format(sTopDepth, "0.0")
         Else
            sTxt = "?"
         End If
         sTxt = sTxt & " - "
         If Not IsNull(rs.Fields("Bottom_Depth").Value) Then
            sBottomDepth = cu.getX(sUnitTbl, "Bottom_Depth", rs.Fields("Bottom_Depth").Value)
            sTxt = sTxt & Format(sBottomDepth, "0.0")
         Else
            sTxt = sTxt & "?"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "Top_Depth")
         vbTable.Cell(lRow, 1).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.cell(lRow, 1).Range
      
      sTxt = ""
      If Not IsNull(rs.Fields("Calcite").Value) Then
         sTxt = rs.Fields("Calcite").Value
         vbTable.Cell(lRow, 2).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.cell(lRow, 2).Range
      
      sTxt = ""
      If Not IsNull(rs.Fields("Dolomite").Value) Then
         sTxt = rs.Fields("Dolomite").Value
         vbTable.Cell(lRow, 3).Range.Text = sTxt
      End If
      'frmReportGenerate.DataValueText sTxt, vbTable.cell(lRow, 3).Range
   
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
   Public Sub DGR_Header(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub DGR_Header(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim rsDummy As ADODB.Recordset
Dim rsWell As ADODB.Recordset
Dim rcSet As ADODB.Recordset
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
Dim dblMidnightDepth As Double, dblPrevDepth As Double
Dim dblSixAMDepth As Double, dblSixAMDepthTVD As Double
Dim bFoundCasing As Boolean
Dim sLastCasing As String
Dim sFITTestType As String
Dim sFIT As String
Dim dblFITVal As Double
Dim dtCasingDate As Date, dtReportDate As Date, lDateDiff As Double
Dim i As Long
Dim b6AM As Boolean

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_Header")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
   'Determine the reporting Period
   '===============================
   sSQL = " SELECT ReportPeriod "
   sSQL = sSQL & " FROM tblAdmin "
   RWEB_Open
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("ReportPeriod").Value) Then
            b6AM = (rs.Fields("ReportPeriod").Value = 1)
         End If
      End If
   End If
   ReleaseObject rs
      
      'Get Morning Report Data
      '========================
      sSQL = " SELECT * "
      sSQL = sSQL & " FROM Morning_Report_Table "
      sSQL = sSQL & " WHERE MRAuto=" & SqlChar(frmReportGenerate.sDGRAuto)
        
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
      lCols = oRptObject.CLayers(1).CComponents.Count
      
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
      
      'Border the data
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
      
      ' Setup well data source
      sSQL = "SELECT Spud_Date,OffShore,Water_Depth,GL_Elevation,Rig_RT_above_Datum,Rig_Name,Cost_Code,AFE_Amount " _
         & " FROM Well_Table WHERE Seq=" & SqlChar(g_WellID)
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      RWEB_Open
      rsWell.Open sSQL, g_Conn, adOpenStatic, adLockBatchOptimistic, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close
      
      frmReportGenerate.DataHeaderText "Date:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Report Number:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Report Period:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Spud Date:", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Days From Spud:", vbTable.Cell(lRowData + 4, 1).Range
      If Not b6AM Then
         frmReportGenerate.DataHeaderText "Depth @ 2400 Hrs:", vbTable.Cell(lRowData + 5, 1).Range
      Else
         frmReportGenerate.DataHeaderText "Depth @ 0600 Hrs:", vbTable.Cell(lRowData + 5, 1).Range
      End If
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 6, 1).Range
      frmReportGenerate.DataHeaderText "Lag Depth:", vbTable.Cell(lRowData + 7, 1).Range
      frmReportGenerate.DataHeaderText "Last Depth:", vbTable.Cell(lRowData + 8, 1).Range
      frmReportGenerate.DataHeaderText "Progress:", vbTable.Cell(lRowData + 9, 1).Range
      
      If rsWell.Fields("Offshore").Value <> 0 Then
         frmReportGenerate.DataHeaderText "Water Depth:", vbTable.Cell(lRowData + 10, 1).Range
      Else
         frmReportGenerate.DataHeaderText "GL Elevation:", vbTable.Cell(lRowData + 10, 1).Range
      End If
      frmReportGenerate.DataHeaderText "RT:", vbTable.Cell(lRowData + 11, 1).Range
      frmReportGenerate.DataHeaderText "AFE Code:", vbTable.Cell(lRowData + 12, 1).Range
      frmReportGenerate.DataHeaderText "AFE Amount:", vbTable.Cell(lRowData + 13, 1).Range
      
      frmReportGenerate.DataHeaderText "Rig:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Bit Diameter:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Last Casing:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "FIT:", vbTable.Cell(lRowData + 3, 3).Range
      frmReportGenerate.DataHeaderText "Mud Weight:", vbTable.Cell(lRowData + 4, 3).Range
      frmReportGenerate.DataHeaderText "ECD:", vbTable.Cell(lRowData + 5, 3).Range
      frmReportGenerate.DataHeaderText "Mud Type:", vbTable.Cell(lRowData + 6, 3).Range
      frmReportGenerate.DataHeaderText "Mud Chlorides:", vbTable.Cell(lRowData + 7, 3).Range
      frmReportGenerate.DataHeaderText "Est. Pore Pressure:", vbTable.Cell(lRowData + 8, 3).Range
      frmReportGenerate.DataHeaderText "DXC:", vbTable.Cell(lRowData + 9, 3).Range
      frmReportGenerate.DataHeaderText "Last Survey:", vbTable.Cell(lRowData + 10, 3).Range
      frmReportGenerate.DataHeaderText "Deviation:", vbTable.Cell(lRowData + 11, 3).Range
      frmReportGenerate.DataHeaderText "Cost to Date:", vbTable.Cell(lRowData + 12, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 13, 3).Range

      sUnitTbl = "Morning_Report_Table"
      
      dblMidnightDepth = 0
      If Not IsNull(rs.Fields("Midnight_Depth").Value) Then
         dblMidnightDepth = cu.getX(sUnitTbl, "Midnight_Depth", rs.Fields("Midnight_Depth").Value)
      End If
      
      dblSixAMDepth = 0
      If Not IsNull(rs.Fields("Six_am_Depth").Value) Then
         dblSixAMDepth = cu.getX(sUnitTbl, "Six_am_Depth", rs.Fields("Six_am_Depth").Value)
      End If
      
      dblSixAMDepthTVD = 0
      If Not IsNull(rs.Fields("Current_TVD").Value) Then
         dblSixAMDepthTVD = cu.getX(sUnitTbl, "Current_TVD", rs.Fields("Current_TVD").Value)
      End If
      
      
      'Find last Depth
      Set rsDummy = New ADODB.Recordset
      rsDummy.CursorLocation = adUseClient
      sSQL = "SELECT MRAuto,Midnight_Depth,Six_am_Depth FROM Morning_Report_Table " _
          & " WHERE HoleID = " & SqlChar(g_HoleID) _
          & " ORDER BY Report_Number"
      RWEB_Open
      rsDummy.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
      Set rsDummy.ActiveConnection = Nothing
      RWEB_Close
      
      If rsDummy.RecordCount > 0 Then
          rsDummy.MoveFirst
          rsDummy.Find "MRAuto=" & SqlChar(frmReportGenerate.sDGRAuto)
          
          On Error Resume Next
          rsDummy.MovePrevious
          On Error GoTo err_handler
      End If
      
      dblPrevDepth = 0
      If Not rsDummy.BOF Then
         ' Midnight_Depth
         If Not b6AM Then
            If Not IsNull(rsDummy.Fields("Midnight_Depth").Value) Then
               dblPrevDepth = cu.getX(sUnitTbl, "Midnight_Depth", rsDummy.Fields("Midnight_Depth").Value)
            End If
         Else
            If Not IsNull(rsDummy.Fields("Six_am_Depth").Value) Then
               dblPrevDepth = cu.getX(sUnitTbl, "Six_am_Depth", rsDummy.Fields("Six_am_Depth").Value)
            End If
         End If
      End If

      'Find Last Casing
      sSQL = "SELECT Well_Casing_Table.WCAuto, Well_Casing_Table.HoleID, " _
         & "Well_Casing_Table.Seq, Well_Casing_Table.String, " _
         & "Well_Casing_Table.Shoe, Well_Casing_Table.Weight, " _
         & "Well_Casing_Table.Casing_ID, Well_Casing_Table.Casing_OD, " _
         & "Well_Casing_Table.Hole_Size, Well_Casing_Table.Shoe_Depth_TVDRT, " _
         & "Well_Casing_Table.Casing_Grade, Well_Casing_Table.Casing_Thread, " _
         & "Well_Casing_Table.Hole_Depth, Well_Casing_Table.Integrity_Test, " _
         & "Well_Casing_Table.Test_Type_Code, Well_Casing_Table.Test_Depth, " _
         & "Well_Casing_Table.TestDateTime, Well_Casing_Table.CsgSetDateTime, " _
         & "tblSideTrack.WellType FROM (Well_Casing_Table INNER JOIN " _
         & "tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID) " _
         & " WHERE (Well_Casing_Table.HoleID=" & SqlChar(g_HoleID) _
         & " AND Well_Casing_Table.Shoe <= " & cu.storeY("Well_Casing_Table", "Shoe", dblMidnightDepth) _
         & ") "
      If UBound(g_ParentHoles, 2) > 0 Then
         For i = 1 To UBound(g_ParentHoles, 2)
            If Not IsNull(g_ParentHoles(2, i)) Then
               sSQL = sSQL _
                  & " OR (Well_Casing_Table.HoleID = " & SqlChar(g_ParentHoles(1, i)) _
                  & " AND Shoe <= " & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(g_ParentHoles(2, i)), 0, g_ParentHoles(2, i))) _
                  & " AND Well_Casing_Table.Shoe <= " & cu.storeY("Well_Casing_Table", "Shoe", dblMidnightDepth) _
                  & ") "
             End If
         Next
      End If
      sSQL = sSQL & " ORDER By Well_Casing_Table.Shoe"
         

      Set rcSet = New ADODB.Recordset
      RWEB_Open
      rcSet.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
      Set rcSet.ActiveConnection = Nothing
      RWEB_Close
      On Error Resume Next
      rcSet.MoveLast
      On Error GoTo err_handler
      
      bFoundCasing = False
   
      Do While Not rcSet.BOF
         If Not IsNull(rcSet.Fields("CsgSetDateTime").Value) Then
            dtCasingDate = Format(rcSet.Fields("CsgSetDateTime").Value, "General Date") ' "dd/mm/yyyy hh:mm:ss")
            dtReportDate = Format((rs.Fields("Report_Date").Value + 1), "General Date") ' "dd/mm/yyyy hh:mm:ss")
            lDateDiff = DateDiff("h", dtCasingDate, dtReportDate)
            If lDateDiff < 0 Then
               rcSet.MovePrevious
            Else
               bFoundCasing = True
               Exit Do
            End If
         Else
            rcSet.MovePrevious
         End If
      Loop

      sFITTestType = ""
      
      If rcSet.RecordCount < 1 Or (Not bFoundCasing) Then
         sLastCasing = "N/A"
         sFIT = "N/A"
      Else
         If rcSet.BOF And rcSet.RecordCount > 0 Then rcSet.MoveFirst  '' is this right?
         'x = cu.getX("Well_Casing_Table", "shoe", rcSet.Fields("shoe").Value)
         If Not IsNull(rcSet.Fields("Test_Type_Code").Value) Then
            sFITTestType = rcSet.Fields("Test_Type_Code").Value
         End If
         sLastCasing = rcSet.Fields("string").Value & " @ "
         If Not IsNull(rcSet.Fields("shoe").Value) Then
            sLastCasing = sLastCasing & Format(cu.getX("Well_Casing_Table", "shoe", rcSet.Fields("shoe").Value), "0.0 ") & cu.Label & " MDRT"
         Else
            sLastCasing = sLastCasing & Format(0, "0.0 ") & cu.Label("Well_Casing_Table", "shoe") & " MDRT"
         End If
         
         'x = cu.getX("Well_Casing_Table", "Test_Depth", rcSet("Test_Depth"))
         dblFITVal = 0
         If Not IsNull(rcSet("Integrity_Test").Value) Then
            dblFITVal = cu.getX("Well_Casing_Table", "Integrity_Test", rcSet.Fields("Integrity_Test").Value)
         End If
         sFIT = Format(dblFITVal, "0.00") & " " & cu.Label("Well_Casing_Table", "Integrity_Test") & " EMW @ "
         If Not IsNull(rcSet.Fields("Test_Depth").Value) Then
            sFIT = sFIT & Format(cu.getX("Well_Casing_Table", "Test_Depth", rcSet.Fields("Test_Depth").Value), "###0.0 ")
         Else
            sFIT = sFIT & Format(0, "0.0 ")
         End If
         sFIT = sFIT & cu.Label("Well_Casing_Table", "Test_Depth") & " MDRT"
      End If

      If sFITTestType <> "" Then
         sSQL = "SELECT Test_Type_Code, Test_Type FROM LU_IntegrityCodeTable WHERE Test_Type_Code = " & sFITTestType
      
         ReleaseObject rcSet
         
         Set rcSet = New ADODB.Recordset
         RWEB_Open
         rcSet.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
         Set rcSet.ActiveConnection = Nothing
         RWEB_Close
         sFITTestType = ""
         If rcSet.State <> adStateClosed Then
            If Not rcSet.EOF Then
               If Not IsNull(rcSet.Fields("Test_Type").Value) Then
                  sFITTestType = rcSet.Fields("Test_Type").Value
               End If
            End If
         End If
      End If
      
      If sFITTestType = "" Then
         sFITTestType = "Integrity Test"
      End If

Dim dCostToDate As Double
      dCostToDate = 0

      If Not IsNull(rs.Fields("Report_Date").Value) Then
         sSQL = "SELECT SUM(Daily_Cost)"
         sSQL = sSQL & " FROM tblSidetrack,Morning_Report_Table "
         sSQL = sSQL & " WHERE Morning_Report_Table.HoleID=tblSidetrack.HoleID "
         '--and tblsidetrack.holeid='{771478E6-6278-496C-812C-7DF5726F90F0}'
         sSQL = sSQL & " AND tblSidetrack.WellID=" & SqlChar(g_WellID) '{D95B45B1-CA59-46A3-AD94-95557712822D}'
         sSQL = sSQL & " AND Report_Date<=" & SqlChar(Format$(rs.Fields("Report_Date").Value, "dd-Mmm-yyyy")) '-- 00:00:00.000'--number<=8
         
         Set rsDummy = New ADODB.Recordset
         rsDummy.CursorLocation = adUseClient
         RWEB_Open
         rsDummy.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
         Set rsDummy.ActiveConnection = Nothing
         RWEB_Close
         
         If rsDummy.State = adStateOpen Then
            If Not IsNull(rsDummy.Fields(0).Value) Then
               dCostToDate = rsDummy.Fields(0).Value
            End If
         End If
         
      End If
      
      'Report Date
      sTxt = ""
      If Not IsNull(rs.Fields("Report_Date").Value) Then
         sTxt = Format$(rs.Fields("Report_Date").Value, "dd Mmmm yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      'Report Number
      sTxt = ""
      If Not IsNull(rs.Fields("Report_Number").Value) Then
         sTxt = rs.Fields("Report_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      'Report Period
      If Not b6AM Then
         sTxt = "00:00 - 24:00 Hours"
      Else
         sTxt = "06:00 - 06:00 Hours"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      'Spud Date
      sTxt = ""
      If Not IsNull(rsWell.Fields("Spud_Date").Value) Then
         sTxt = Format$(rsWell.Fields("Spud_Date").Value, "dd-Mmm-yyyy hh:mm") & " Hours"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      'Days From Spud
      sTxt = ""
      If Not IsNull(rsWell.Fields("Spud_Date").Value) Then
         If Not b6AM Then
            sTxt = Format((rs.Fields("Report_Date").Value + (TimeValue("23:59:59")) - rsWell.Fields("Spud_Date")), "0.0")
         Else
            sTxt = Format((rs.Fields("Report_Date").Value + (TimeValue("05:59:59")) - rsWell.Fields("Spud_Date")), "0.0")
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range

      'Depth @ 2400/0600 Hrs
      sTxt = ""
      If Not b6AM Then
         sTxt = Format(dblMidnightDepth, "0.0") & " " & cu.Label(sUnitTbl, "Midnight_Depth") & " MDRT"
      Else
         sTxt = Format(dblSixAMDepth, "0.0") & " " & cu.Label(sUnitTbl, "Six_am_Depth") & " MDRT"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range

      'Depth @ 2400/0600 Hrs TVDRT
      sTxt = ""
      If Not b6AM Then
         If Not IsNull(rs.Fields("Midnight_TVDRT").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Midnight_TVDRT", rs.Fields("Midnight_TVDRT").Value), "0.0") & " " & cu.Label & " TVDRT"
         End If
      Else
         If Not IsNull(rs.Fields("Current_TVD").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Current_TVD", rs.Fields("Current_TVD").Value), "0.0") & " " & cu.Label & " TVDRT"
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 2).Range

      'Lag Depth
      sTxt = ""
      If Not IsNull(rs.Fields("Lag_Depth").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Lag_Depth", rs.Fields("Lag_Depth").Value), "0.0") & " " & cu.Label & " MDRT"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 7, 2).Range

      'Last Depth
      sTxt = Format(dblPrevDepth, "0.0") & " " & cu.Label(sUnitTbl, "Midnight_Depth") & " MDRT"
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 8, 2).Range

      'Progress
      If Not b6AM Then
         sTxt = Format(dblMidnightDepth - dblPrevDepth, "0.0") & " " & cu.Label(sUnitTbl, "Midnight_Depth")
      Else
         sTxt = Format(dblSixAMDepth - dblPrevDepth, "0.0") & " " & cu.Label(sUnitTbl, "Six_am_Depth")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 9, 2).Range

      'Water Depth
      sTxt = ""
      If rsWell.Fields("Offshore").Value <> 0 Then
         If Not IsNull(rsWell.Fields("Water_Depth").Value) Then
            sTxt = Format(cu.getX("Well_Table", "Water_Depth", rsWell.Fields("Water_Depth").Value), "0.0") & " " & cu.Label
         End If
      Else
         If Not IsNull(rsWell.Fields("GL_Elevation").Value) Then
            sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("GL_Elevation").Value), "0.0") & " " & cu.Label
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 10, 2).Range

      'RT
      sTxt = ""
      If Not IsNull(rsWell.Fields("Rig_RT_above_Datum").Value) Then
         sTxt = Format(cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell.Fields("Rig_RT_above_Datum").Value), "0.0") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 11, 2).Range


      'AFE Cost Code
      sTxt = ""
      If Not IsNull(rsWell.Fields("Cost_Code").Value) Then
         sTxt = rsWell.Fields("Cost_Code").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 12, 2).Range

      'AFE Amount
      sTxt = ""
      If Not IsNull(rsWell.Fields("AFE_Amount").Value) Then
         sTxt = Format$(rsWell.Fields("AFE_Amount").Value, "Currency")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 13, 2).Range



      'Rig
      sTxt = ""
      If Not IsNull(rsWell.Fields("Rig_Name").Value) Then
         sTxt = rsWell.Fields("Rig_Name").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range
      
      'Bit Diameter
      sTxt = ""
      If Not IsNull(rs.Fields("Bit_Size").Value) Then
         If StrComp(cu.Label(sUnitTbl, "Bit_Size"), "mm", vbTextCompare) = 0 Then
            sTxt = Format(cu.getX(sUnitTbl, "Bit_Size", rs.Fields("Bit_Size").Value), "0") & " " & cu.Label
         Else
            sTxt = Format(cu.getX(sUnitTbl, "Bit_Size", rs.Fields("Bit_Size").Value), "0.000") & " " & cu.Label
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      'Last Casing
      sTxt = sLastCasing
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      'FIT
      sTxt = sFITTestType
      frmReportGenerate.DataHeaderText sTxt, vbTable.Cell(lRowData + 3, 3).Range
      sTxt = sFIT
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range


      'Mud Weight
      sTxt = ""
      If Not IsNull(rs.Fields("Mud_Weight").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rs.Fields("Mud_Weight").Value), "0.00") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 4).Range

      'ECD
      sTxt = ""
      If Not IsNull(rs.Fields("ECD_TD").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ECD_TD", rs.Fields("ECD_TD").Value), "0.00") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 4).Range

      'Mud Type
      sTxt = ""
      If Not IsNull(rs.Fields("Mud_Type").Value) Then
         sTxt = rs.Fields("Mud_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 4).Range

      'Mud Chlorides
      sTxt = ""
      If Not IsNull(rs.Fields("Chlorides").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Chlorides", rs.Fields("Chlorides").Value), "0") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 7, 4).Range

      'Est. Pore Pressure
      sTxt = ""
      If Not IsNull(rs.Fields("Pore_Pressure").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Pore_Pressure", rs.Fields("Pore_Pressure").Value), "0.00") & " " & cu.Label
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 8, 4).Range

      'DXC
      sTxt = ""
      If Not IsNull(rs.Fields("Dxc").Value) Then
         sTxt = rs.Fields("Dxc").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 9, 4).Range

      'Last Survey
      sTxt = ""
      If Not IsNull(rs.Fields("LastSurveyDepth").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "LastSurveyDepth", rs.Fields("LastSurveyDepth").Value), "0.0") & " " & cu.Label & " MDRT"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 10, 4).Range

      'Deviation
      sTxt = ""
      If Not IsNull(rs.Fields("LastSurveyInclination").Value) Then
      
         sTxt = "Incl. " & Format(cu.getX(sUnitTbl, "LastSurveyInclination", rs.Fields("LastSurveyInclination").Value), "0.00")
         
        If cu.Label = Chr$(176) Then
           sTxt = sTxt & cu.Label
        Else
           sTxt = sTxt & " " & cu.Label
        End If
         
         'sTxt = "Incl. " & Format(rs.Fields("LastSurveyInclination").Value, "0.00") & Chr$(176)
      End If
      If Not IsNull(rs.Fields("LastSurveyAzimuth").Value) Then
         If Len(sTxt) > 0 Then
            sTxt = sTxt & vbCrLf
         End If
         
          
         sTxt = sTxt & "Az. " & Format(cu.getX(sUnitTbl, "LastSurveyAzimuth", rs.Fields("LastSurveyAzimuth").Value), "0.00")
         
        If cu.Label = Chr$(176) Then
           sTxt = sTxt & cu.Label
        Else
           sTxt = sTxt & " " & cu.Label
        End If
         'sTxt = sTxt & "Az. " & Format(rs.Fields("LastSurveyAzimuth").Value, "0.00") & Chr$(176)
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 11, 4).Range

      'Cost To Date
      sTxt = ""
      'If Not IsNull(rsWell.Fields("111t").Value) Then
         sTxt = Format$(dCostToDate, "Currency")
      'End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 12, 4).Range

   
exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
      
   ReleaseObject rcSet
   ReleaseObject rsWell
   ReleaseObject rsDummy
   ReleaseObject rs
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub DGR_Geologists(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub DGR_Geologists(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sGeologists As String
Dim dtReportDate As Date

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("DGR_Geologists")
   
   sSQL = " SELECT Report_Date"  'H24_Summary "
   sSQL = sSQL & " FROM Morning_Report_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(frmReportGenerate.sDGRAuto)

      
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
   
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         dtReportDate = rs.Fields("Report_Date").Value
         
         sSQL = ""
         sSQL = sSQL & " SELECT People.SName, People.FName, People.date_on,People.date_off,People.positionid"
         sSQL = sSQL & " FROM (People INNER JOIN LU_Positions ON"
         sSQL = sSQL & "    People.PositionID=LU_Positions.PositionID AND LU_Positions.PositionType LIKE '%Geol%' )"
         sSQL = sSQL & " WHERE (People.WellID = " & SqlChar(g_WellID) 'D95B45B1-CA59-46A3-AD94-95557712822D'
         sSQL = sSQL & " AND (People.Date_On <= " & SqlChar(Format$(dtReportDate, "dd-Mmm-yyyy")) & " )"
         sSQL = sSQL & " AND ((People.Date_Off Is Null) Or (People.Date_Off >= " & SqlChar(Format$(dtReportDate, "dd-Mmm-yyyy")) & " )))"
         sSQL = sSQL & " ORDER BY Seq"
         
         RWEB_Open
         Set rs = New ADODB.Recordset
         rs.CursorLocation = adUseClient
         rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rs.ActiveConnection = Nothing
         RWEB_Close
         
         sGeologists = ""
         If rs.State = adStateOpen Then
            If Not rs.EOF Then
               Do While Not rs.EOF
                  If Len(sGeologists) > 0 Then
                     sGeologists = sGeologists & ", " & rs.Fields("FName").Value & " " & rs.Fields("SName").Value ' & " "
                  Else
                     sGeologists = rs.Fields("FName").Value & " " & rs.Fields("SName").Value ' & " "
                  End If
                  rs.MoveNext
               Loop
               
               
               Set vbRange = vbSection.Range
               vbRange.Start = vbRange.End
               
               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               lRow = 1
               
               Set oLayer = oRptObject.CLayers(1)
               
               With vbTable.Rows(lRow)
                  .Cells(1).Width = sngSectionWidth * (oLayer.CComponents(1).WidthPct / 100)
               End With
               
               vbTable.Cell(lRow, 1).Select
               
               Set vbRange = vbTable.Rows(lRow).Range
               vbRange.End = vbTable.Rows(lRow).Range.End
               
               lRowData = lRow
               'If Not (rs.BOF And rs.EOF) Then
               '   rs.MoveFirst
                  
                  Set oRow = vbTable.Rows(lRow)
                  
                  frmReportGenerate.DataValueText sGeologists, oRow.Cells(1).Range
               
               '   sTxt = ""
               '   If Not IsNull(rs.Fields(sField).Value) Then
               '      sTxt = rs.Fields(sField).Value
               '      oRow.Cells(1).Range.Text = sTxt
               '   End If
                  
                  DoEvents
               'End If
               
            '   If bUserPressedCancel Then
            '      GoTo exit_sub
            '   End If
               
               'Border the data
               vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
               vbRange.End = vbTable.Range.End
               frmReportGenerate.Border vbRange
            End If
         End If
      
      End If
   End If
      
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

