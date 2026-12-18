Attribute VB_Name = "modCoring"
Option Explicit


#If EarlyBind Then
   Public Sub CORE_Header(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub CORE_Header(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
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
Dim dblStart As Double
Dim dblEnd As Double
Dim dblCutLen As Double
Dim dblRecovery As Double

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("CORE_Header")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      sSQL = sSQL & " SELECT Core_Date,Core_Number,Core_Diameter,Hole_Size,Outer_Barrel_Length,Inner_Barrel_Type, "
      sSQL = sSQL & "     Mud_Type,Mud_Weight,Start_Depth,End_Depth,ROP_Min,ROP_Max,ROP_Avg,Bit_Type, "
      sSQL = sSQL & "     Recovery_Length,FTAuto,ContractorTypeLinkID,Comments "
      sSQL = sSQL & " FROM Core_Header_Table "
      sSQL = sSQL & " WHERE CHAuto=" & SqlChar(frmReportGenerate.sCoreAuto)
        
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
      
      
      frmReportGenerate.DataHeaderText "Core Number:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Hole Size:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Barrel Length:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Barrel Type:", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Mud Type:", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Mud Weight:", vbTable.Cell(lRowData + 5, 1).Range
      frmReportGenerate.DataHeaderText "ROP Min:", vbTable.Cell(lRowData + 6, 1).Range
      frmReportGenerate.DataHeaderText "ROP Max:", vbTable.Cell(lRowData + 7, 1).Range
      frmReportGenerate.DataHeaderText "ROP Avg:", vbTable.Cell(lRowData + 8, 1).Range
      
      frmReportGenerate.DataHeaderText "Comments:", vbTable.Cell(lRowData + 9, 1).Range
      
      frmReportGenerate.DataHeaderText "Date:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Service Company:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Core Diameter:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "Bit Type:", vbTable.Cell(lRowData + 3, 3).Range
      frmReportGenerate.DataHeaderText "Start Depth:", vbTable.Cell(lRowData + 4, 3).Range
      frmReportGenerate.DataHeaderText "End Depth:", vbTable.Cell(lRowData + 5, 3).Range
      frmReportGenerate.DataHeaderText "Cut Length:", vbTable.Cell(lRowData + 6, 3).Range
      frmReportGenerate.DataHeaderText "Recovery Length:", vbTable.Cell(lRowData + 7, 3).Range
      frmReportGenerate.DataHeaderText "Formation:", vbTable.Cell(lRowData + 8, 3).Range

      sUnitTbl = "Core_Header_Table"
      
      'Core Number
      sTxt = ""
      If Not IsNull(rsWell.Fields("Core_Number").Value) Then
         sTxt = rsWell.Fields("Core_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      'Hole Size
      sTxt = ""
      If Not IsNull(rsWell.Fields("Hole_Size").Value) Then
         If StrComp(cu.Label(sUnitTbl, "Hole_Size"), "mm", vbTextCompare) = 0 Then
            sTxt = Format(cu.getX(sUnitTbl, "Hole_Size", rsWell.Fields("Hole_Size").Value), "0") & " (" & cu.Label & ")"
         Else
            sTxt = Format(cu.getX(sUnitTbl, "Hole_Size", rsWell.Fields("Hole_Size").Value), "0.000") & " (" & cu.Label & ")"
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      'Barrel Length
      sTxt = ""
      If Not IsNull(rsWell.Fields("Outer_Barrel_Length").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Outer_Barrel_Length", rsWell.Fields("Outer_Barrel_Length").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      'Barrel Type
      sTxt = ""
      If Not IsNull(rsWell.Fields("Inner_Barrel_Type").Value) Then
         sTxt = rsWell.Fields("Inner_Barrel_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      'Mud Type
      sTxt = ""
      If Not IsNull(rsWell.Fields("Mud_Type").Value) Then
         sTxt = rsWell.Fields("Mud_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range

      'Mud Weight
      sTxt = ""
      If Not IsNull(rsWell.Fields("Mud_Weight").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rsWell.Fields("Mud_Weight").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range

      'ROP Min
      sTxt = ""
      If Not IsNull(rsWell.Fields("ROP_Min").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ROP_Min", rsWell.Fields("ROP_Min").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 2).Range

      'ROP Max
      sTxt = ""
      If Not IsNull(rsWell.Fields("ROP_Max").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ROP_Max", rsWell.Fields("ROP_Max").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 7, 2).Range

      'ROP Avg
      sTxt = ""
      If Not IsNull(rsWell.Fields("ROP_Avg").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ROP_Avg", rsWell.Fields("ROP_Avg").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 8, 2).Range



      'Core Date
      sTxt = ""
      If Not IsNull(rsWell.Fields("Core_Date").Value) Then
         sTxt = Format(rsWell.Fields("Core_Date").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range
      
      'Service Company
      sTxt = ""
      If Not IsNull(rsWell.Fields("ContractorTypeLinkID").Value) Then
         sTxt = frmReportGenerate.GetContractor(rsWell.Fields("ContractorTypeLinkID").Value)
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      'Core Diameter
      sTxt = ""
      If Not IsNull(rsWell.Fields("Core_Diameter").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Core_Diameter", rsWell.Fields("Core_Diameter").Value), "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      'Bit Type
      sTxt = ""
      If Not IsNull(rsWell.Fields("Bit_Type").Value) Then
         sTxt = rsWell.Fields("Bit_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range


      'Start Depth
      sTxt = ""
      If Not IsNull(rsWell.Fields("Start_Depth").Value) Then
         dblStart = cu.getX(sUnitTbl, "Start_Depth", rsWell.Fields("Start_Depth").Value)
         sTxt = Format(dblStart, "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 4).Range

      'End Depth
      sTxt = ""
      If Not IsNull(rsWell.Fields("End_Depth").Value) Then
         dblEnd = cu.getX(sUnitTbl, "End_Depth", rsWell.Fields("End_Depth").Value)
         sTxt = Format(dblEnd, "0.00") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 4).Range

      'Cut Length
      sTxt = ""
      dblCutLen = dblEnd - dblStart
      sTxt = Format(dblCutLen, "0.00") & " (" & cu.Label(sUnitTbl, "Start_Depth") & ")"
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 4).Range

      'Recovery Length
      sTxt = ""
      If Not IsNull(rsWell.Fields("Recovery_Length").Value) Then
         dblRecovery = cu.getX(sUnitTbl, "Recovery_Length", rsWell.Fields("Recovery_Length").Value)
         sTxt = Format(dblRecovery, "0.00") & " " & cu.Label
         If dblCutLen <> 0 Then
            sTxt = sTxt & "   (" & Format(Abs(dblRecovery / dblCutLen * 100), "0.00") & "%)"
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 7, 4).Range

      'Formation
      sTxt = ""
      If Not IsNull(rsWell.Fields("FTAuto").Value) Then
         sTxt = frmReportGenerate.GetFormation(rsWell.Fields("FTAuto").Value)
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 8, 4).Range


      'Comments
      sTxt = ""
      If Not IsNull(rsWell.Fields("Comments").Value) Then
         sTxt = rsWell.Fields("Comments").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 9, 2).Range

   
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
   Public Sub CORE_Descriptions(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub CORE_Descriptions(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sCoreAuto As String
Dim sThisCoreAuto As String
Dim lBoldLen As Long
Dim lRowData As Long
Dim sngFluro As Single

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("CORE_Descriptions")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr


'   sSQL = " SELECT C.MCAuto,CD.Lithology_PC, CD.Descriptions, CD.Fluorescence, CD.Fluorescence_PC, "
'   sSQL = sSQL & "     C.coreno, C.core_depth, LD.Long_Desc LithDesc, LD1.Long_Desc QualDesc"
'   sSQL = sSQL & " FROM  (((tblMCoreDescriptions CD INNER JOIN tblMcores C ON CD.MCAuto = C.MCAuto)"
'   sSQL = sSQL & "    INNER JOIN LU_Litho_Dictionary LD ON CD.Lithology = LD.Litho_Id)"
'   sSQL = sSQL & "    LEFT OUTER JOIN LU_Litho_Dictionary LD1 ON CD.Lithology_Qualifier = LD1.Litho_Id)"
'   sSQL = sSQL & " WHERE C.WRAuto = " & SqlChar(frmReportGenerate.sCoreAuto)
'   sSQL = sSQL & " ORDER BY C.coreno"
      
   sSQL = " SELECT CC.CCAuto, CC.Chip_Number, CC.Chip_Depth,"
   sSQL = sSQL & "    CD.Lithology_PC,CD.Descriptions, CD.Fluorescence_PC,CD.Fluorescence, CC.Comments,"
   sSQL = sSQL & "    LD.Long_Desc LithDesc, LD1.Long_Desc QualDesc"
   sSQL = sSQL & " FROM (((Core_Descriptions_Table CD INNER JOIN LU_Litho_Dictionary LD ON"
   sSQL = sSQL & "         CD.Lithology = LD.Litho_Id)"
   sSQL = sSQL & "     LEFT OUTER JOIN LU_Litho_Dictionary LD1 ON CD.Lithology_Qualifier = LD1.Litho_Id)"
   sSQL = sSQL & "     INNER JOIN Core_Chips_Table CC ON CD.CCAuto= CC.CCAuto)"
   sSQL = sSQL & " WHERE CC.CHAuto = " & SqlChar(frmReportGenerate.sCoreAuto)
   sSQL = sSQL & " ORDER BY CC.Chip_Number "
      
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
      
      'vbTable.Cell(lRow, 1).Select
      'vbWord.Selection.InsertRowsBelow 1
      vbTable.Rows.Add
      
      'Border the header
      'vbRange.Start = vbTable.Rows(lRow).Cells(1).Range.Start
      'vbRange.End = vbTable.Range.End
      'Border vbRange
      
      frmReportGenerate.DataHeaderText "Core Chip", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "Chip Depth", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataHeaderText "Lithology / Shows", vbTable.Cell(lRow, 3).Range
      
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Core_Chips_Table", "Chip_Depth") & ")", vbTable.Cell(lRow + 1, 2).Range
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
         'vbWord.Selection.InsertRowsBelow (1)
         vbTable.Rows.Add
      End If
      
      sCoreAuto = ""
      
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
         
            
         sThisCoreAuto = rs.Fields("CCAuto").Value
         
         If sCoreAuto <> sThisCoreAuto Then
            'If lRow <> lRowData Then
              'x vbTable.Rows(lRow - 1).range.ParagraphFormat.SpaceAfter = 8
            'End If
         
            'If Not IsNull(rs.Fields("Interval_Top_Depth").Value) Then
               'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
               sTxt = rs.Fields("Chip_Number").Value
               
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
            
            sTxt = Format(cu.getX("Core_Chips_Table", "Chip_Depth", rs.Fields("Chip_Depth").Value), "0.0")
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
            sTxt = sTxt & rs.Fields("Descriptions").Value '& ""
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
               sTxt = "FLUORESCENCE : (" & Format(sngFluro) & "%)  "
            ElseIf sngFluro = 0.1 Then
               sTxt = "FLUORESCENCE : (Trace)  "
            Else
               sTxt = "FLUORESCENCE : (Nil Direct)  "
            End If
            
            If Not IsNull(rs.Fields("Fluorescence").Value) Then
               sTxt = sTxt & rs.Fields("Fluorescence").Value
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
         
        If Not IsNull(rs.Fields("Comments").Value) Then
         
            sTxt = rs.Fields("Comments").Value
            If Len(sTxt) > 0 Then
               lRow = lRow + 1
               
               Set oRow = vbTable.Rows.Add '(oRow)
               oRow.Cells(3).Range.Text = sTxt
            End If
            'oRow.Range.ParagraphFormat.SpaceAfter = 4
            
        End If
         
         sCoreAuto = sThisCoreAuto     'rs.Fields("CDAuto").Value
         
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


