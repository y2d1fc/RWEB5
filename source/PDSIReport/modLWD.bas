Attribute VB_Name = "modLWD"
Option Explicit

#If EarlyBind Then
   Public Sub LWD_HoleData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_HoleData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sTopDepth As Double, sBottomDepth As Double

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Hole")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT BR.BitSize,LWD.LWDpipTag,LWD.LWDCsgShoe,LWD.MaxCircBHT,"
   sSQL = sSQL & "   HD.InclStart, HD.InclEnd, HD.AzStart, HD.AzEnd"
   sSQL = sSQL & " FROM LWD_HEADER LWD "
   sSQL = sSQL & "   LEFT OUTER JOIN LWD_HOLE_DATA HD on HD.LWDHeader_ID = LWD.LWDHeader_ID"
   sSQL = sSQL & "   LEFT OUTER JOIN BitRunData BR on LWD.BitRun_ID = BR.BitRun_ID"
   sSQL = sSQL & " WHERE LWD.LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   frmReportGenerate.DataHeaderText "Hole Size", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Incl. Start", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Incl. End", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Az. Start", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Az. End", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Pip Tag Depth", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Csg Shoe Depth", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Max BHT", vbTable.Cell(lRow, 8).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   vbTable.Rows.Add
   lRow = lRow + 1
   vbTable.Cell(lRow, 1).Range.Text = "(" & cu.Label("BitRunData", "BitSize") & ")"
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label("LWD_HOLE_DATA", "InclStart") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label("LWD_HOLE_DATA", "InclEnd") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label("LWD_HOLE_DATA", "AzStart") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label("LWD_HOLE_DATA", "AzEnd") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label("LWD_HEADER", "LWDpipTag") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label("LWD_HEADER", "LWDCsgShoe") & ")"
   vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label("LWD_HEADER", "MaxCircBHT") & ")"
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 8).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("BitSize").Value) Then
         sTxt = Format$(cu.getX("BitRunData", "BitSize", rs.Fields("BitSize").Value), "0.0")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("InclStart").Value) Then
         sTxt = Format$(cu.getX("LWD_HOLE_DATA", "InclStart", rs.Fields("InclStart").Value), "0.00")
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("InclEnd").Value) Then
         sTxt = Format$(cu.getX("LWD_HOLE_DATA", "InclEnd", rs.Fields("InclEnd").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("AzEnd").Value) Then
         sTxt = Format$(cu.getX("LWD_HOLE_DATA", "AzStart", rs.Fields("AzStart").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("AzEnd").Value) Then
         sTxt = Format$(cu.getX("LWD_HOLE_DATA", "AzEnd", rs.Fields("AzEnd").Value), "0.0")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LWDpipTag").Value) Then
         sTxt = Format$(cu.getX("LWD_HEADER", "LWDpipTag", rs.Fields("LWDpipTag").Value), "0.0")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("LWDCsgShoe").Value) Then
         sTxt = Format$(cu.getX("LWD_HEADER", "LWDCsgShoe", rs.Fields("LWDCsgShoe").Value), "0.0")
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("MaxCircBHT").Value) Then
         sTxt = Format$(cu.getX("LWD_HEADER", "MaxCircBHT", rs.Fields("MaxCircBHT").Value), "0.00")
         oRow.Cells(8).Range.Text = sTxt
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
   Public Sub LWD_Drilling(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_Drilling(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single
Dim dDepthIn As Double, dDepthOut As Double
Dim sDrilled As Double
Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Drilling")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT DepthIn,DepthOut,Avg_ROP,Avg_WOB,Avg_Torq,Avg_FlowRate,Avg_SPP"
   sSQL = sSQL & " FROM LWD_Header LEFT OUTER JOIN BitRunData ON LWD_Header.BitRun_ID=BitRunData.BitRun_ID "
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   frmReportGenerate.DataHeaderText "Drilled", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Avg ROP", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Avg WOB", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Avg Torque", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Avg Flow", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Avg SPP", vbTable.Cell(lRow, 6).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
   'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
   
   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "BitRunData"
   vbTable.Cell(lRow, 1).Range.Text = "(" & cu.Label(sUnitTbl, "DepthIn") & ")"
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_ROP") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_WOB") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_Torq") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_FlowRate") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_SPP") & ")"
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      dDepthIn = 0
      dDepthOut = 0
      
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         dDepthIn = cu.getX(sUnitTbl, "DepthIn", rs.Fields("DepthIn").Value)
         If Not IsNull(rs.Fields("DepthOut").Value) Then
            dDepthOut = cu.getX(sUnitTbl, "DepthOut", rs.Fields("DepthOut").Value)
         
            sDrilled = Abs(dDepthOut - dDepthIn)
            sTxt = Format$(sDrilled, "0.00")
            oRow.Cells(1).Range.Text = sTxt
         End If
      End If
      
      If Not IsNull(rs.Fields("Avg_ROP").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Avg_ROP", rs.Fields("Avg_ROP").Value), "0.0")
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Avg_WOB").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Avg_WOB", rs.Fields("Avg_WOB").Value), "0.0")
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Avg_Torq").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Avg_Torq", rs.Fields("Avg_Torq").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Avg_FlowRate").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Avg_FlowRate", rs.Fields("Avg_FlowRate").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Avg_SPP").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Avg_SPP", rs.Fields("Avg_SPP").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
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
   Public Sub LWD_BitData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_BitData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim dDepthIn As Double, dDepthOut As Double
Dim sDrilled As Double
Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Bit")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT BitRunNo,DepthIn,DepthOut,BitMaker,BitType,No_Jets,IADC_BitGrade"
   sSQL = sSQL & " FROM LWD_Header LEFT OUTER JOIN BitRunData ON LWD_Header.BitRun_ID=BitRunData.BitRun_ID "
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   frmReportGenerate.DataHeaderText "Bit Run #", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Manufacturer", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Bit Type", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "No Jets", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Depth In", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Depth Out", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Drilled", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Bit Condition", vbTable.Cell(lRow, 8).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   For lCol = 2 To 7
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "BitRunData"
   'vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Avg_Torq") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "DepthIn") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "DepthOut") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "DepthOut") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
         frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 8).Range
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 8).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      
         For lCol = 2 To 7
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            vbTable.Cell(lRow, lCol).LeftPadding = 0
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      dDepthIn = 0
      dDepthOut = 0
      
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         dDepthIn = cu.getX(sUnitTbl, "DepthIn", rs.Fields("DepthIn").Value)
         If Not IsNull(rs.Fields("DepthOut").Value) Then
            dDepthOut = cu.getX(sUnitTbl, "DepthOut", rs.Fields("DepthOut").Value)
         
            sDrilled = Abs(dDepthOut - dDepthIn)
            sTxt = Format$(sDrilled, "0.00")
            oRow.Cells(1).Range.Text = sTxt
         End If
      End If
      
      If Not IsNull(rs.Fields("BitRunNo").Value) Then
         sTxt = rs.Fields("BitRunNo").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("BitMaker").Value) Then
         sTxt = rs.Fields("BitMaker").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("BitType").Value) Then
         sTxt = rs.Fields("BitType").Value
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("No_Jets").Value) Then
         sTxt = Format$(rs.Fields("No_Jets").Value, "0")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         sTxt = Format$(dDepthIn, "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DepthIn").Value) Then
         sTxt = Format$(dDepthOut, "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DepthIn").Value) And (Not IsNull(rs.Fields("DepthOut").Value)) Then
         sTxt = Format$(sDrilled, "0.00")
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("IADC_BitGrade").Value) Then
         sTxt = rs.Fields("IADC_BitGrade").Value
         oRow.Cells(8).Range.Text = sTxt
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
   Public Sub LWD_MudDataWaterBased(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_MudDataWaterBased(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_MudWater")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT MudName,MudWeight,FViscosity,Chlorides,Corr_Solids_pc,KCL_pc,Rmf,Rm,Rmc,Rmf_Temp,Rm_Temp,Rmc_Temp"
   sSQL = sSQL & " FROM LWD_Header LEFT OUTER JOIN MUD_DATA ON LWD_Header.MudData_ID=MUD_DATA.MudData_ID "
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   sSQL = sSQL & " AND MudType=0 "
   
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
   frmReportGenerate.DataHeaderText "Mud Name", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Mud Wt.", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Viscosity", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Chlorides", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Solids", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "KCL", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Rmf", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Rm", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Rmc", vbTable.Cell(lRow, 9).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   For lCol = 2 To 9
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "MUD_DATA"
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "MudWeight") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "FViscosity") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Chlorides") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "Corr_Solids_pc") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "KCL_pc") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "Rmf") & ")"
   vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label(sUnitTbl, "Rm") & ")"
   vbTable.Cell(lRow, 9).Range.Text = "(" & cu.Label(sUnitTbl, "Rmc") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 9
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            Else
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("MudName").Value) Then
         sTxt = rs.Fields("MudName").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("MudWeight").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "MudWeight", rs.Fields("MudWeight").Value), "0.00")
         oRow.Cells(2).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("FViscosity").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "FViscosity", rs.Fields("FViscosity").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Chlorides").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Chlorides", rs.Fields("Chlorides").Value), "0.0")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Corr_Solids_pc").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Corr_Solids_pc", rs.Fields("Corr_Solids_pc").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("KCL_pc").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "KCL_pc", rs.Fields("KCL_pc").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Rmf").Value) And (Not IsNull(rs.Fields("Rmf_Temp").Value)) Then
         If Not IsNull(rs.Fields("Rmf").Value) Then
            sTxt = Format$(cu.getX(sUnitTbl, "Rmf", rs.Fields("Rmf").Value), "0.0000")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Rmf_Temp").Value) Then
            sTxt = sTxt & " @ " & Format$(cu.getX(sUnitTbl, "Rmf_Temp", rs.Fields("Rmf_Temp").Value), "0.0") & " " & cu.Label
         Else
            sTxt = sTxt & " @ ? " & cu.Label(sUnitTbl, "Rmf_Temp")
         End If
         oRow.Cells(7).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Rm").Value) And (Not IsNull(rs.Fields("Rm_Temp").Value)) Then
         If Not IsNull(rs.Fields("Rm").Value) Then
            sTxt = Format$(cu.getX(sUnitTbl, "Rm", rs.Fields("Rm").Value), "0.0000")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Rm_Temp").Value) Then
            sTxt = sTxt & " @ " & Format$(cu.getX(sUnitTbl, "Rm_Temp", rs.Fields("Rm_Temp").Value), "0.0") & " " & cu.Label
         Else
            sTxt = sTxt & " @ ? " & cu.Label(sUnitTbl, "Rm_Temp")
         End If
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Rmc").Value) And (Not IsNull(rs.Fields("Rmc_Temp").Value)) Then
         If Not IsNull(rs.Fields("Rmc").Value) Then
            sTxt = Format$(cu.getX(sUnitTbl, "Rmc", rs.Fields("Rmc").Value), "0.0000")
         Else
            sTxt = "?"
         End If
         If Not IsNull(rs.Fields("Rmc_Temp").Value) Then
            sTxt = sTxt & " @ " & Format$(cu.getX(sUnitTbl, "Rmc_Temp", rs.Fields("Rmc_Temp").Value), "0.0") & " " & cu.Label
         Else
            sTxt = sTxt & " @ ? " & cu.Label(sUnitTbl, "Rmc_Temp")
         End If
         oRow.Cells(9).Range.Text = sTxt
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
   Public Sub LWD_MudDataOilBased(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_MudDataOilBased(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_MudOil")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT MudName,MudWeight,FViscosity,Corr_Solids_pc,ElectricalStability,WaterPhaseSal,EsterWaterRatio,CaCl2,HotMudWeight "
   sSQL = sSQL & " FROM LWD_Header LEFT OUTER JOIN MUD_DATA ON LWD_Header.MudData_ID=MUD_DATA.MudData_ID "
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   sSQL = sSQL & " AND MudType <> 0 "
   sSQL = sSQL & " AND MudType IS NOT NULL "
   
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
   frmReportGenerate.DataHeaderText "Mud Name", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Mud Wt.", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Viscosity", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Solids", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Elect. Stab.", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "WPS", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Ester Water Ratio", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "CaCl2", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Hot Mud Wt.", vbTable.Cell(lRow, 9).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   For lCol = 2 To 9
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "MUD_DATA"
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "MudWeight") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "FViscosity") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Corr_Solids_pc") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "ElectricalStability") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "WaterPhaseSal") & ")"
   'vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "Rmf") & ")"
   vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label(sUnitTbl, "CaCl2") & ")"
   vbTable.Cell(lRow, 9).Range.Text = "(" & cu.Label(sUnitTbl, "HotMudWeight") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 9
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("MudName").Value) Then
         sTxt = rs.Fields("MudName").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("MudWeight").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "MudWeight", rs.Fields("MudWeight").Value), "0.00")
         oRow.Cells(2).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("FViscosity").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "FViscosity", rs.Fields("FViscosity").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("Corr_Solids_pc").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "Corr_Solids_pc", rs.Fields("Corr_Solids_pc").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("ElectricalStability").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "ElectricalStability", rs.Fields("ElectricalStability").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("WaterPhaseSal").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "WaterPhaseSal", rs.Fields("WaterPhaseSal").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("EsterWaterRatio").Value) Then
         sTxt = rs.Fields("EsterWaterRatio").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("CaCl2").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "CaCl2", rs.Fields("CaCl2").Value), "0.00")
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("HotMudWeight").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "HotMudWeight", rs.Fields("HotMudWeight").Value), "0.00")
         oRow.Cells(9).Range.Text = sTxt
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
   Public Sub LWD_Telemetry(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_Telemetry(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Telemetry")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT TelemetryType_Desc,PulserPowerType,ToolPower,PulserFreq,TelemetryRate,PulserAh_In,PulserAh_Out "
   'sSQL = sSQL & " FROM LWD_Header LEFT OUTER JOIN MUD_DATA ON LWD_Header.MudData_ID=MUD_DATA.MudData_ID "
   sSQL = sSQL & " FROM LWD_TELEMETRY "
   sSQL = sSQL & "   LEFT OUTER JOIN  LU_LWD_TELEMETRYTYPES ON LWD_TELEMETRY.TelemetryType_ID = LU_LWD_TELEMETRYTYPES.TelemetryType_ID"
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   'sSQL = sSQL & " AND MudType <> 0 "
   'sSQL = sSQL & " AND MudType IS NOT NULL "
   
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
   frmReportGenerate.DataHeaderText "Telemetry Type", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Pulser Power", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Tool Power", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Pulser Freq.", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Telemetry Rate", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Pulser Amp hrs In", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Pulser Amp hrs Out", vbTable.Cell(lRow, 7).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   For lCol = 2 To 7
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "LWD_TELEMETRY"
   
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "PulserFreq") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(Bits/Sec)"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "PulserAh_In") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "PulserAh_Out") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 7
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("TelemetryType_Desc").Value) Then
         sTxt = rs.Fields("TelemetryType_Desc").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("PulserPowerType").Value) Then
         If rs.Fields("PulserPowerType").Value = 0 Then
            oRow.Cells(2).Range.Text = "Turbine"
         Else
            oRow.Cells(2).Range.Text = "Battery"
         End If
      Else
         oRow.Cells(2).Range.Text = "N/A"
      End If
   
      If Not IsNull(rs.Fields("ToolPower").Value) Then
         If rs.Fields("ToolPower").Value = 0 Then
            oRow.Cells(3).Range.Text = "Turbine"
         Else
            oRow.Cells(3).Range.Text = "Battery"
         End If
      Else
         oRow.Cells(3).Range.Text = "N/A"
      End If
   
      If Not IsNull(rs.Fields("PulserFreq").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "PulserFreq", rs.Fields("PulserFreq").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("TelemetryRate").Value) Then
         sTxt = Format$(rs.Fields("TelemetryRate").Value, "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      sTxt = "N/A"
      If Not IsNull(rs.Fields("PulserPowerType").Value) Then
         If rs.Fields("PulserPowerType").Value <> 0 Then
            If Not IsNull(rs.Fields("PulserAh_In").Value) Then
               sTxt = Format$(cu.getX(sUnitTbl, "PulserAh_In", rs.Fields("PulserAh_In").Value), "0.00")
            Else
               sTxt = ""
            End If
         End If
      End If
      oRow.Cells(6).Range.Text = sTxt
   
      sTxt = "N/A"
      If Not IsNull(rs.Fields("PulserAh_Out").Value) Then
         If rs.Fields("PulserPowerType").Value <> 0 Then
            If Not IsNull(rs.Fields("PulserAh_Out").Value) Then
               sTxt = Format$(cu.getX(sUnitTbl, "PulserAh_Out", rs.Fields("PulserAh_Out").Value), "0.00")
            Else
               sTxt = ""
            End If
         End If
      End If
      oRow.Cells(7).Range.Text = sTxt
   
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
   Public Sub LWD_TelemetryBattery(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_TelemetryBattery(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_TelemetryBattery")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT ToolPower,ToolBatteryType,ToolBatteryAh_In,ToolBatteryAh_Out,ToolMemoryIn,StartTimeDelay,MinFlowRate, "
   sSQL = sSQL & "   ExpectedFlowRate,PressureDrop,ChokeSize,MaxExpectedROP "
   sSQL = sSQL & " FROM LWD_TELEMETRY "
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
            On Error Resume Next
            vbTable.Cell(lRow, lCol).Width = sngSectionWidth - sngRowWidth
            On Error GoTo err_handler
         End If
      Next
   Next
   
   lRow = 1
   frmReportGenerate.DataHeaderText "Tool Bat. Type", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Tool Bat. A.h In", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Tool Bat. A.h Out", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Tool Memory", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Start Time Delay", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Min. Flow Rate", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Expected Flow", vbTable.Cell(lRow, 7).Range
   frmReportGenerate.DataHeaderText "Pressure Drop", vbTable.Cell(lRow, 8).Range
   frmReportGenerate.DataHeaderText "Restrictor Size", vbTable.Cell(lRow, 9).Range
   frmReportGenerate.DataHeaderText "Maximum Expected ROP", vbTable.Cell(lRow, 10).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   For lCol = 2 To 10
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "LWD_TELEMETRY"
   
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "ToolBatteryAh_In") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "ToolBatteryAh_Out") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(MBytes)"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "StartTimeDelay") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "MinFlowRate") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "ExpectedFlowRate") & ")"
   vbTable.Cell(lRow, 8).Range.Text = "(" & cu.Label(sUnitTbl, "PressureDrop") & ")"
   vbTable.Cell(lRow, 9).Range.Text = "(" & cu.Label(sUnitTbl, "ChokeSize") & ")"
   vbTable.Cell(lRow, 10).Range.Text = "(" & cu.Label(sUnitTbl, "MaxExpectedROP") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 10
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("ToolBatteryType").Value) Then
         sTxt = rs.Fields("ToolBatteryType").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      sTxt = "N/A"
      If Not IsNull(rs.Fields("ToolPower").Value) Then
         If rs.Fields("ToolPower").Value <> 0 Then
            If Not IsNull(rs.Fields("ToolBatteryAh_In").Value) Then
               sTxt = Format$(cu.getX(sUnitTbl, "ToolBatteryAh_In", rs.Fields("ToolBatteryAh_In").Value), "0.0")
            Else
               sTxt = ""
            End If
         End If
      End If
      oRow.Cells(2).Range.Text = sTxt
   
      sTxt = "N/A"
      If Not IsNull(rs.Fields("ToolPower").Value) Then
         If rs.Fields("ToolPower").Value <> 0 Then
            If Not IsNull(rs.Fields("ToolBatteryAh_Out").Value) Then
               sTxt = Format$(cu.getX(sUnitTbl, "ToolBatteryAh_Out", rs.Fields("ToolBatteryAh_Out").Value), "0.0")
            Else
               sTxt = ""
            End If
         End If
      End If
      oRow.Cells(3).Range.Text = sTxt
   
      If Not IsNull(rs.Fields("ToolMemoryIn").Value) Then
         sTxt = Format$(rs.Fields("ToolMemoryIn").Value, "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("StartTimeDelay").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "StartTimeDelay", rs.Fields("StartTimeDelay").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("MinFlowRate").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "MinFlowRate", rs.Fields("MinFlowRate").Value), "0")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("ExpectedFlowRate").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "ExpectedFlowRate", rs.Fields("ExpectedFlowRate").Value), "0")
         oRow.Cells(7).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("PressureDrop").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "PressureDrop", rs.Fields("PressureDrop").Value), "0")
         oRow.Cells(8).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("ChokeSize").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "ChokeSize", rs.Fields("ChokeSize").Value), "0.00")
         oRow.Cells(9).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("MaxExpectedROP").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "MaxExpectedROP", rs.Fields("MaxExpectedROP").Value), "0.0")
         oRow.Cells(10).Range.Text = sTxt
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
   Public Sub LWD_Tool(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_Tool(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Tool")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT DISTINCT T.ToolSN, T.DataRate, T.DataDensity, T.DistanceToBit, LL.LLSourceID,"
   sSQL = sSQL & "     Meas.ToolMeasType_Desc, Mnem.ToolMnemonic"
   sSQL = sSQL & " FROM (((LWD_TOOLS T INNER JOIN LU_LWD_TOOL_SPECS TS ON T.LU_Tool_ID = TS.ToolSpec_ID)"
   sSQL = sSQL & "     LEFT OUTER JOIN Lessons_Learnt LL ON T.Tool_ID = LL.LLSourceID)"
   sSQL = sSQL & "     INNER JOIN LU_LWD_TOOL_MEASTYPES Meas ON TS.ToolMeasType_ID = Meas.ToolMeasType_ID)"
   sSQL = sSQL & "     INNER JOIN LU_LWD_TOOL_MNEMONICS Mnem ON TS.ToolMnemonic_Id = Mnem.ToolMnemonic_ID"
   sSQL = sSQL & " WHERE T.LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   frmReportGenerate.DataHeaderText "Failure", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Tool Name", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Tool Type", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Tool Serial No.", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Distance To Bit", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Data Rate", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Data Density", vbTable.Cell(lRow, 7).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   vbTable.Cell(lRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 4).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   
   For lCol = 2 To 7
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "LWD_TOOLS"
   
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "DistanceToBit") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "DataRate") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "DataDensity") & ")"
   
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 7
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            'If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            'End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 4).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)
      
      If Not IsNull(rs.Fields("LLSourceID").Value) Then
         sTxt = "Failed"
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("ToolMnemonic").Value) Then
         sTxt = rs.Fields("ToolMnemonic").Value
         oRow.Cells(2).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("ToolMeasType_Desc").Value) Then
         sTxt = rs.Fields("ToolMeasType_Desc").Value
         oRow.Cells(3).Range.Text = sTxt
      End If
      If Not IsNull(rs.Fields("ToolSN").Value) Then
         sTxt = rs.Fields("ToolSN").Value
         oRow.Cells(4).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DistanceToBit").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "DistanceToBit", rs.Fields("DistanceToBit").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DataRate").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "DataRate", rs.Fields("DataRate").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If
   
      If Not IsNull(rs.Fields("DataDensity").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "DataDensity", rs.Fields("DataDensity").Value), "0.00")
         oRow.Cells(7).Range.Text = sTxt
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
   Public Sub LWD_Operations(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_Operations(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim sCurDate As String
Dim dtStart As Date, dtEnd As Date
Dim nMins As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Operations")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   sSQL = sSQL & " SELECT C.Class_Name, SC.SubClass_Name, O.DateTimeStart, O.DateTimeEnd, O.Description"
   sSQL = sSQL & " FROM ((LU_LWD_SUBCLASS SC INNER JOIN LU_LWD_CLASS C ON SC.Class_ID = C.Class_ID)"
   sSQL = sSQL & "     INNER JOIN LWD_OPS O ON SC.SubClass_ID = O.SubClass_ID)"
   sSQL = sSQL & " WHERE O.LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   sSQL = sSQL & " ORDER BY  O.DateTimeStart ASC"
   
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
   frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Time From", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Time To", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Elapsed Time", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Code", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Event", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Description", vbTable.Cell(lRow, 7).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 7).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   
   For lCol = 2 To 7
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   'vbTable.Rows.Add
   'lRow = lRow + 1
   'sUnitTbl = "LWD_TOOLS"
   
   'vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "DistanceToBit") & ")"
   'vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "DataRate") & ")"
   'vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "DataDensity") & ")"
   
   sCurDate = ""
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 7
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            'If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            'End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         'vbTable.Cell(lRow, 5).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 7).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)

      If Not IsNull(rs.Fields("DateTimeStart").Value) Then
         dtStart = rs.Fields("DateTimeStart").Value
         sTxt = Format$(dtStart, "dd-Mmm-yyyy")
         If sTxt <> sCurDate Then
            sCurDate = sTxt
            oRow.Cells(1).Range.Text = sTxt
         End If
      
         sTxt = Format$(dtStart, "hh:nn")
         oRow.Cells(2).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("DateTimeEnd").Value) Then
         dtEnd = rs.Fields("DateTimeEnd").Value
         sTxt = Format$(dtEnd, "hh:nn")
         oRow.Cells(3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("DateTimeStart").Value) And (Not IsNull(rs.Fields("DateTimeEnd").Value)) Then
         nMins = DateDiff("n", dtStart, dtEnd)
         sTxt = Format$(nMins / 60, "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("Class_Name").Value) Then
         sTxt = rs.Fields("Class_Name").Value
         oRow.Cells(5).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("SubClass_Name").Value) Then
         sTxt = rs.Fields("SubClass_Name").Value
         oRow.Cells(6).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("Description").Value) Then
         sTxt = rs.Fields("Description").Value
         oRow.Cells(7).Range.Text = sTxt
      End If
   
   
      rs.MoveNext
   Loop
   
   'Border the Header
   If lRowData <> 0 Then
      vbRange.Start = vbTable.Rows(lRowData - 1).Cells(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
   
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
   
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
   Public Sub LWD_Acquisition(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_Acquisition(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim dStart As Date, dEnd As Date
Dim sUnitTbl As String
Dim sCurLogType As String
Dim sCurLogMode As String
Dim sThisLogType As String, sThisLogMode As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_Acquisition")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   sSQL = sSQL & " SELECT DA.LoggingType,DA.LoggingMode,DA.Start_Interval,DA.End_Interval,"
   sSQL = sSQL & "     DA.Comments,DQ.Data_Quality_Desc,TM.ToolMnemonic"
   sSQL = sSQL & " FROM (((LWD_DATA_ACQUISITION DA INNER JOIN LWD_TOOLS T ON DA.Tool_ID = T.Tool_ID)"
   sSQL = sSQL & "     LEFT OUTER JOIN LU_LWD_DATAQUALITY DQ ON DA.Data_Quality = DQ.Data_Quality_Id)"
   sSQL = sSQL & "     INNER JOIN LU_LWD_TOOL_SPECS TS ON T.LU_Tool_ID = TS.ToolSpec_ID)"
   sSQL = sSQL & "     INNER JOIN LU_LWD_TOOL_MNEMONICS TM ON TS.ToolMnemonic_Id = TM.ToolMnemonic_ID"
   sSQL = sSQL & " WHERE T.LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   sSQL = sSQL & " ORDER BY DA.LoggingType,DA.LoggingMode,ToolData_ID"
   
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
   frmReportGenerate.DataHeaderText "Tool Name", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Start Depth", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "End Depth", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Interval", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Data Quality", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRow, 6).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   
   For lCol = 2 To 6
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "LWD_DATA_ACQUISITION"
   
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "Start_Interval") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "End_Interval") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Start_Interval") & ")"
   
   sCurLogType = ""
   sCurLogMode = ""
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 6
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      sThisLogType = "RealTime"
      If Not IsNull(rs.Fields("LoggingType").Value) Then
         If rs.Fields("LoggingType").Value <> 0 Then
            sThisLogType = "Recorded"
         End If
      End If
      
      If sCurLogType <> sThisLogType Then
         sCurLogType = sThisLogType
         sCurLogMode = ""
         
         vbTable.Rows.Add
         lRow = lRow + 1
         'Set oRow = vbTable.Rows(lRow - 1)
         frmReportGenerate.DataHeaderText sCurLogType, vbTable.Cell(lRow - 1, 1).Range
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
      
      End If
      
      sThisLogMode = "Drilling"
      If Not IsNull(rs.Fields("LoggingMode").Value) Then
         If rs.Fields("LoggingMode").Value <> 0 Then
            sThisLogMode = "Wiping"
         End If
      End If
      
      If sCurLogMode <> sThisLogMode Then
         sCurLogMode = sThisLogMode
         
         vbTable.Rows.Add
         lRow = lRow + 1
         frmReportGenerate.DataHeaderText sCurLogMode, vbTable.Cell(lRow - 1, 1).Range
      
         Set oRow = vbTable.Rows(lRow - 1)
         oRow.Cells.Merge
      End If
      
      Set oRow = vbTable.Rows(lRow)

      If Not IsNull(rs.Fields("ToolMnemonic").Value) Then
         sTxt = rs.Fields("ToolMnemonic").Value
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("Start_Interval").Value) Then
         dStart = cu.getX(sUnitTbl, "Start_Interval", rs.Fields("Start_Interval").Value)
         sTxt = Format$(dStart, "0.0")
         oRow.Cells(2).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("End_Interval").Value) Then
         dEnd = cu.getX(sUnitTbl, "End_Interval", rs.Fields("End_Interval").Value)
         sTxt = Format$(dEnd, "0.0")
         oRow.Cells(3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("Start_Interval").Value) And (Not IsNull(rs.Fields("End_Interval").Value)) Then
         sTxt = Format$(dEnd - dStart, "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("Data_Quality_Desc").Value) Then
         sTxt = rs.Fields("Data_Quality_Desc").Value
         oRow.Cells(5).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("Comments").Value) Then
         sTxt = rs.Fields("Comments").Value
         oRow.Cells(6).Range.Text = sTxt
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
   Public Sub LWD_TimeAnalysis(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_TimeAnalysis(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

Dim dStart As Date, dEnd As Date
Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_TimeAnalysis")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   sSQL = sSQL & " SELECT DateTimeIn,DateTimeOut,TotDrillingTime,TotWipingTime,TotTrippingTime,TotPumpTime,TotDownTime,TotLostTime"
   sSQL = sSQL & " FROM LWD_TIME_DATA"
   sSQL = sSQL & " WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   
   'For Each oLayer In oRptObject.CLayers
   Set oLayer = oRptObject.CLayers(1)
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
   'Next
   
   'lRow = 1
   frmReportGenerate.DataHeaderText "Date / Time in Hole", vbTable.Cell(lRow, 1).Range
   
   frmReportGenerate.DataHeaderText "Date / Time Out of Hole", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow, 4).Range
   
   If Not IsNull(rs.Fields("DateTimeIn").Value) Then
      dStart = rs.Fields("DateTimeIn").Value
      frmReportGenerate.DataValueText Format$(dStart, "dd-MMM-yyyy hh:nn"), vbTable.Cell(lRow, 2).Range
   Else
      frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
   End If
   
   If Not IsNull(rs.Fields("DateTimeOut").Value) Then
      dEnd = rs.Fields("DateTimeOut").Value
      frmReportGenerate.DataValueText Format$(dEnd, "dd-MMM-yyyy hh:nn"), vbTable.Cell(lRow, 4).Range
   Else
      frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
   End If
   
   vbTable.Rows.Add
   lRow = lRow + 1
   
   
   Set oLayer = oRptObject.CLayers(2)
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
   
   'lRow = 3
   frmReportGenerate.DataHeaderText "Total Time In Hole", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Total Drilling Time", vbTable.Cell(lRow, 2).Range
   frmReportGenerate.DataHeaderText "Total Wiping Time", vbTable.Cell(lRow, 3).Range
   frmReportGenerate.DataHeaderText "Total Trip Time", vbTable.Cell(lRow, 4).Range
   frmReportGenerate.DataHeaderText "Total Pump Time", vbTable.Cell(lRow, 5).Range
   frmReportGenerate.DataHeaderText "Total Down Time", vbTable.Cell(lRow, 6).Range
   frmReportGenerate.DataHeaderText "Total Lost Time", vbTable.Cell(lRow, 7).Range
   
   vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
   
   'vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   'vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
   
   For lCol = 1 To 7
      'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
      'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
      vbTable.Cell(lRow, lCol).LeftPadding = 0
      vbTable.Cell(lRow, lCol).RightPadding = 0
   Next

   vbTable.Rows.Add
   lRow = lRow + 1
   sUnitTbl = "LWD_TIME_DATA"
   
   vbTable.Cell(lRow, 1).Range.Text = "(h)"
   vbTable.Cell(lRow, 2).Range.Text = "(" & cu.Label(sUnitTbl, "TotDrillingTime") & ")"
   vbTable.Cell(lRow, 3).Range.Text = "(" & cu.Label(sUnitTbl, "TotWipingTime") & ")"
   vbTable.Cell(lRow, 4).Range.Text = "(" & cu.Label(sUnitTbl, "TotTrippingTime") & ")"
   vbTable.Cell(lRow, 5).Range.Text = "(" & cu.Label(sUnitTbl, "TotPumpTime") & ")"
   vbTable.Cell(lRow, 6).Range.Text = "(" & cu.Label(sUnitTbl, "TotDownTime") & ")"
   vbTable.Cell(lRow, 7).Range.Text = "(" & cu.Label(sUnitTbl, "TotLostTime") & ")"
   
   lRowData = 0
   Do While Not rs.EOF
      
      vbTable.Rows.Add
      lRow = lRow + 1
      
      If lRowData = 0 Then
         lRowData = lRow
      
         For lCol = 1 To 7
            'vbTable.Cell(lRow, 1).Borders(wdBorderRight).Visible = True
            'vbTable.Cell(lRow, 2).Borders(wdBorderRight).Visible = True
            'If lCol < 7 Then
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range
            'Else
            '   frmReportGenerate.DataValueText "", vbTable.Cell(lRow, lCol).Range, 8
            'End If
            'If lCol <> 1 Then
               vbTable.Cell(lRow, lCol).LeftPadding = 0
            'End If
            vbTable.Cell(lRow, lCol).RightPadding = 0
         Next
      
         vbTable.Rows(lRow).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         'vbTable.Cell(lRow, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
         'vbTable.Cell(lRow, 6).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
      End If
      
      Set oRow = vbTable.Rows(lRow)

      If Not IsNull(rs.Fields("DateTimeIn").Value) And (Not IsNull(rs.Fields("DateTimeOut").Value)) Then
         sTxt = Format$(DateDiff("n", dStart, dEnd) / 60, "0.00")
         oRow.Cells(1).Range.Text = sTxt
      End If
      
      If Not IsNull(rs.Fields("TotDrillingTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotDrillingTime", rs.Fields("TotDrillingTime").Value), "0.00")
         oRow.Cells(2).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("TotWipingTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotWipingTime", rs.Fields("TotWipingTime").Value), "0.00")
         oRow.Cells(3).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("TotTrippingTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotTrippingTime", rs.Fields("TotTrippingTime").Value), "0.00")
         oRow.Cells(4).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("TotPumpTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotPumpTime", rs.Fields("TotPumpTime").Value), "0.00")
         oRow.Cells(5).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("TotDownTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotDownTime", rs.Fields("TotDownTime").Value), "0.00")
         oRow.Cells(6).Range.Text = sTxt
      End If

      If Not IsNull(rs.Fields("TotLostTime").Value) Then
         sTxt = Format$(cu.getX(sUnitTbl, "TotLostTime", rs.Fields("TotLostTime").Value), "0.00")
         oRow.Cells(7).Range.Text = sTxt
      End If

      rs.MoveNext
   Loop
   
   'Border the Header
   'If lRowData <> 0 Then
   '   vbRange.Start = vbTable.Rows(lRowData - 2).Cells(1).Range.Start
   '   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   '   frmReportGenerate.Border vbRange
   
      'Border the data
      'vbRange.Start = vbTable.Rows(lRowData).Cells(1).Range.Start
      'vbRange.End = vbTable.Range.End
      'frmReportGenerate.Border vbRange
   
      'vbTable.Rows(lRowData - 2).HeadingFormat = True
      'vbTable.Rows(lRowData - 1).HeadingFormat = True
   'Else
      vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
   'End If
   
   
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
   Public Sub LWD_RunData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub LWD_RunData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngRowWidth As Single

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("LWD_RunData")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = ""
   sSQL = sSQL & "  SELECT RunNo,SCRunNo,Engineers, LU_MasterContractors.ContractorName"
   sSQL = sSQL & "  FROM LWD_HEADER "
   sSQL = sSQL & "      LEFT OUTER JOIN LU_MasterContractors ON LWD_HEADER.ServiceCo_ID = LU_MasterContractors.ContractorID"
   sSQL = sSQL & "  WHERE LWDHeader_ID = " & SqlChar(frmReportGenerate.sLWDAuto)
   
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
   
   'For Each oLayer In oRptObject.CLayers
   Set oLayer = oRptObject.CLayers(1)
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
   'Next
   
   'lRow = 1
   frmReportGenerate.DataHeaderText "Run Number", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Serv. Co. Run Number", vbTable.Cell(lRow, 3).Range
   
   sTxt = ""
   If Not IsNull(rs.Fields("RunNo").Value) Then
      sTxt = rs.Fields("RunNo").Value
   End If
   frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
   sTxt = ""
   If Not IsNull(rs.Fields("SCRunNo").Value) Then
      sTxt = rs.Fields("SCRunNo").Value
   End If
   frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
   
   Set oLayer = oRptObject.CLayers(2)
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
   
   'lRow = 3
   frmReportGenerate.DataHeaderText "Engineer(s)", vbTable.Cell(lRow, 1).Range
   frmReportGenerate.DataHeaderText "Service Company", vbTable.Cell(lRow, 3).Range
   
   sTxt = ""
   If Not IsNull(rs.Fields("Engineers").Value) Then
      sTxt = rs.Fields("Engineers").Value
   End If
   frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
   sTxt = ""
   If Not IsNull(rs.Fields("ContractorName").Value) Then
      sTxt = rs.Fields("ContractorName").Value
   End If
   frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
      
   vbRange.Start = vbTable.Rows(1).Cells(1).Range.Start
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

