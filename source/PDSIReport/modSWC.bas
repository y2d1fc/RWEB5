Attribute VB_Name = "modSWC"
Option Explicit

Private mlCount As Long
Private mlBought As Long
Private mlMisfires As Long
Private mlLostinHole As Long
Private mlRejected As Long
Private mlEmpty As Long


#If EarlyBind Then
   Public Sub SWC_ShotHeader(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub SWC_ShotHeader(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("SWC_ShotHeader")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT WR.Run_Number, WR.Run_Date, WH.Suite, WH.Engineers, WH.Witnesses, WH.Bit_Size, "
         sSQL = sSQL & "     W.Well, W.Contract_Operator, MC.ContractorName, ST.WellType "
         sSQL = sSQL & " FROM Wireline_Run_Table WR, Wireline_Header_Table WH, tblSideTrack ST, "
         sSQL = sSQL & "     LU_ContractorTypeLink CTL, Well_Table W, LU_MasterContractors MC "
         sSQL = sSQL & " WHERE WR.WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
         sSQL = sSQL & " AND WR.WHAuto = WH.WHAuto"
         sSQL = sSQL & " AND WH.HoleID = ST.HoleID"
         sSQL = sSQL & " AND WH.ContractorTypeLinkID = CTL.ContractorTypeLinkID"
         sSQL = sSQL & " AND ST.WellID = W.Seq"
         sSQL = sSQL & " AND CTL.ContractorID = MC.ContractorID"
      Else
         sSQL = sSQL & " SELECT WR.Run_Number, WR.Run_Date, WH.Suite, WH.Engineers, WH.Witnesses, WH.Bit_Size, "
         sSQL = sSQL & "     W.Well, W.Contract_Operator, MC.ContractorName, ST.WellType "
         sSQL = sSQL & " FROM ((((Wireline_Run_Table WR INNER JOIN Wireline_Header_Table WH ON WR.WHAuto = WH.WHAuto)"
         sSQL = sSQL & "     INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID)"
         sSQL = sSQL & "     INNER JOIN LU_ContractorTypeLink CTL ON WH.ContractorTypeLinkID = CTL.ContractorTypeLinkID)"
         sSQL = sSQL & "     INNER JOIN Well_Table W ON ST.WellID = W.Seq)"
         sSQL = sSQL & "     INNER JOIN LU_MasterContractors MC ON CTL.ContractorID = MC.ContractorID"
         sSQL = sSQL & " WHERE WR.WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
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
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Well Name:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Suite Number:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Run Number:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Run Date:", vbTable.Cell(lRowData + 3, 1).Range
      
      frmReportGenerate.DataHeaderText "Service Company:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Logging Engineers:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Witnesses:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "Hole Size:", vbTable.Cell(lRowData + 3, 3).Range

      'Well Name
      sTxt = ""
      If Not IsNull(rsWell.Fields("Well").Value) Then
         sTxt = rsWell.Fields("Well").Value
         If Not IsNull(rsWell.Fields("WellType").Value) Then
            If UCase(rsWell.Fields("WellType").Value) <> "MAIN" Then
               sTxt = sTxt & "-" & rsWell.Fields("WellType").Value
            End If
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      'Suite #
      sTxt = ""
      If Not IsNull(rsWell.Fields("Suite").Value) Then
         sTxt = rsWell.Fields("Suite").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      'Run #
      sTxt = ""
      If Not IsNull(rsWell.Fields("Run_Number").Value) Then
         sTxt = rsWell.Fields("Run_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      'Run Date
      sTxt = ""
      If Not IsNull(rsWell.Fields("Run_Date").Value) Then
         sTxt = Format(rsWell.Fields("Run_Date").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      'Service Company
      sTxt = ""
      If Not IsNull(rsWell.Fields("ContractorName").Value) Then
         sTxt = rsWell.Fields("ContractorName").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      'Engineers
      sTxt = ""
      If Not IsNull(rsWell.Fields("Engineers").Value) Then
         sTxt = rsWell.Fields("Engineers").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      'Witnesses
      sTxt = ""
      If Not IsNull(rsWell.Fields("Witnesses").Value) Then
         sTxt = rsWell.Fields("Witnesses").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      'Hole Size
      sTxt = ""
      If Not IsNull(rsWell.Fields("Bit_Size").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Bit_Size", rsWell.Fields("Bit_Size").Value), "0.000") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range

   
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
   Public Sub SWC_ShotTotals(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub SWC_ShotTotals(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
'Dim rs As ADODB.Recordset
'Dim rsHeader As ADODB.Recordset
'Dim rsDetail As ADODB.Recordset
Dim sTxt As String
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
Dim lvar As Long
Dim lCols As Long

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("SWC_ShotTotals")

      
      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
         sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      If oRptObject.ShowHeading Then
         frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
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
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Range.End
      frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Total Cores Attempted:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Total Cores Lost in Hole:", vbTable.Cell(lRowData + 1, 1).Range
      
      frmReportGenerate.DataHeaderText "Total Cores Bought:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Total Cores Empty:", vbTable.Cell(lRowData + 1, 3).Range
      
      frmReportGenerate.DataHeaderText "Total Misfires:", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Total Rejected:", vbTable.Cell(lRowData + 1, 5).Range
      
      GetShotTotals
      
      'Total Cores Attempted
      frmReportGenerate.DataValueText CStr(mlCount), vbTable.Cell(lRowData, 2).Range

      'Total Cores Lost in Hole
      frmReportGenerate.DataValueText CStr(mlLostinHole), vbTable.Cell(lRowData + 1, 2).Range

      'Total Cores Bought
      frmReportGenerate.DataValueText CStr(mlBought), vbTable.Cell(lRowData, 4).Range

      'Total Cores Empty
      frmReportGenerate.DataValueText CStr(mlEmpty), vbTable.Cell(lRowData + 1, 4).Range

      'Total Cores Bought
      frmReportGenerate.DataValueText CStr(mlBought), vbTable.Cell(lRowData, 6).Range

      'Total Cores Empty
      frmReportGenerate.DataValueText CStr(mlEmpty), vbTable.Cell(lRowData + 1, 6).Range


   
exit_sub:
   ReleaseObject vbTable
   'ReleaseObject oRow
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   'ReleaseObject rs
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub SWC_Shots(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub SWC_Shots(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("SWC_Shots")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT ST.Shot_Number,ST.SWC_Number,ST.SWC_Depth,ST.Bullet_Type,ST.Ring_Size, "
         sSQL = sSQL & "    ST.Charge_Size,ST.GR,ST.Sonic_Delta_t,ST.Caliper_Size,ST.Expected_Lithology,"
         sSQL = sSQL & "    ST.Shot_Type,ST.Tension_Pull,ST.Result,ST.Recovery_Length,ST.Recovery_Quality,"
         sSQL = sSQL & "    ST.Comments,R.Run_Number "
         sSQL = sSQL & " FROM SWC_Shot_Table ST,Wireline_Run_Table R "
         sSQL = sSQL & " WHERE ST.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
         sSQL = sSQL & " ORDER BY ST.Shot_Number"
      Else
         sSQL = sSQL & " SELECT ST.Shot_Number,ST.SWC_Number,ST.SWC_Depth,ST.Bullet_Type,ST.Ring_Size, "
         sSQL = sSQL & "    ST.Charge_Size,ST.GR,ST.Sonic_Delta_t,ST.Caliper_Size,ST.Expected_Lithology,"
         sSQL = sSQL & "    ST.Shot_Type,ST.Tension_Pull,ST.Result,ST.Recovery_Length,ST.Recovery_Quality,"
         sSQL = sSQL & "    ST.Comments,R.Run_Number "
         sSQL = sSQL & " FROM SWC_Shot_Table ST INNER JOIN Wireline_Run_Table R ON ST.WRAuto = R.WRAuto"
         sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
         sSQL = sSQL & " ORDER BY ST.Shot_Number"
      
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
      
      
      frmReportGenerate.DataHeaderText "Shot #", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "SWC #", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "SWC Depth", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Bullet Type", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Ring Size", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Charge", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "GR", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "Sonic Delta t", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "Hole Size", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "Expected Lithology", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "Shot Type", vbTable.Cell(lRowData, 11).Range
      frmReportGenerate.DataHeaderText "Ten. Pull", vbTable.Cell(lRowData, 12).Range
      frmReportGenerate.DataHeaderText "Result", vbTable.Cell(lRowData, 13).Range
      frmReportGenerate.DataHeaderText "Rec. Length", vbTable.Cell(lRowData, 14).Range
      frmReportGenerate.DataHeaderText "Recovery Quality", vbTable.Cell(lRowData, 15).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData, 16).Range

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
               
               With .Cell(lRowData, 16)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
               End With
               
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "SWC_Shot_Table"
      
      vbTable.Cell(lRowData, 1).Range.Text = ""
      vbTable.Cell(lRowData, 2).Range.Text = ""
      vbTable.Cell(lRowData, 3).Range.Text = "(" & cu.Label(sUnitTbl, "SWC_Depth") & ")"
      vbTable.Cell(lRowData, 4).Range.Text = ""
      vbTable.Cell(lRowData, 5).Range.Text = ""
      vbTable.Cell(lRowData, 6).Range.Text = "(" & cu.Label(sUnitTbl, "Charge_Size") & ")"
      vbTable.Cell(lRowData, 7).Range.Text = "(" & cu.Label(sUnitTbl, "GR") & ")"
      vbTable.Cell(lRowData, 8).Range.Text = "(" & cu.Label(sUnitTbl, "Sonic_Delta_t") & ")"
      vbTable.Cell(lRowData, 9).Range.Text = "(" & cu.Label(sUnitTbl, "Caliper_Size") & ")"
      vbTable.Cell(lRowData, 10).Range.Text = ""
      vbTable.Cell(lRowData, 11).Range.Text = ""
      vbTable.Cell(lRowData, 12).Range.Text = "(" & cu.Label(sUnitTbl, "Tension_Pull") & ")"
      vbTable.Cell(lRowData, 13).Range.Text = ""
      vbTable.Cell(lRowData, 14).Range.Text = "(" & cu.Label(sUnitTbl, "Recovery_Length") & ")"
      vbTable.Cell(lRowData, 15).Range.Text = ""
      vbTable.Cell(lRowData, 16).Range.Text = ""
      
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
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 12).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 13).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 14).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 15).Range
               frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 16).Range
               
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
               
               With .Cell(lRow, 16)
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
         If Not IsNull(rsWell.Fields("Shot_Number").Value) Then
            sTxt = rsWell.Fields("Shot_Number").Value
         End If
         vbTable.Cell(lRow, 1).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("SWC_Number").Value) Then
            sTxt = rsWell.Fields("SWC_Number").Value
         End If
         vbTable.Cell(lRow, 2).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("SWC_Depth").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "SWC_Depth", rsWell.Fields("SWC_Depth").Value), "0.0")
         End If
         vbTable.Cell(lRow, 3).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Bullet_Type").Value) Then
            sTxt = rsWell.Fields("Bullet_Type").Value
         End If
         vbTable.Cell(lRow, 4).Range = sTxt

         sTxt = ""
         If Not IsNull(rsWell.Fields("Ring_Size").Value) Then
            sTxt = rsWell.Fields("Ring_Size").Value
         End If
         vbTable.Cell(lRow, 5).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Charge_Size").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Charge_Size", rsWell.Fields("Charge_Size").Value), "0.00")
         End If
         vbTable.Cell(lRow, 6).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("GR").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "GR", rsWell.Fields("GR").Value), "0.0")
         End If
         vbTable.Cell(lRow, 7).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Sonic_Delta_t").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Sonic_Delta_t", rsWell.Fields("Sonic_Delta_t").Value), "0.0")
         End If
         vbTable.Cell(lRow, 8).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Caliper_Size").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Caliper_Size", rsWell.Fields("Caliper_Size").Value), "0.0")
         End If
         vbTable.Cell(lRow, 9).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Expected_Lithology").Value) Then
            sTxt = rsWell.Fields("Expected_Lithology").Value
         End If
         vbTable.Cell(lRow, 10).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Shot_Type").Value) Then
            sTxt = rsWell.Fields("Shot_Type").Value
         End If
         vbTable.Cell(lRow, 11).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Tension_Pull").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Tension_Pull", rsWell.Fields("Tension_Pull").Value), "0.0")
         End If
         vbTable.Cell(lRow, 12).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Result").Value) Then
            sTxt = rsWell.Fields("Result").Value
         End If
         vbTable.Cell(lRow, 13).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Recovery_Length").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Recovery_Length", rsWell.Fields("Recovery_Length").Value), "0.00")
         End If
         vbTable.Cell(lRow, 14).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Recovery_Quality").Value) Then
            sTxt = rsWell.Fields("Recovery_Quality").Value
         End If
         vbTable.Cell(lRow, 15).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Comments").Value) Then
            sTxt = rsWell.Fields("Comments").Value
         End If
         vbTable.Cell(lRow, 16).Range = sTxt
         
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
   Public Sub SWC_Remarks(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub SWC_Remarks(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("SWC_Remarks")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Comments"
         sSQL = sSQL & " FROM Wireline_Run_Table "
         sSQL = sSQL & " WHERE WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
      Else
         sSQL = sSQL & " SELECT Comments"
         sSQL = sSQL & " FROM Wireline_Run_Table "
         sSQL = sSQL & " WHERE WRAuto=" & SqlChar(frmReportGenerate.sWRAuto)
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
      
      frmReportGenerate.DataHeaderText "Remarks:", vbTable.Cell(lRow, 1).Range
      
      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      'sUnitTbl = "SWC_Shot_Table"
      
      If Not IsNull(rsWell.Fields("Comments").Value) Then
         frmReportGenerate.DataValueText rsWell.Fields("Comments").Value, vbTable.Cell(lRow, 1).Range
      End If
      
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



Private Sub GetShotTotals()

Dim sSQL  As String
Dim rcSet As ADODB.Recordset

   On Error GoTo err_handler
   
   'Get all the shot Result Data to add to the report.
   sSQL = "SELECT Count(Shot_Number) AS ThisTotal FROM SWC_Shot_Table " _
      & " WHERE SWC_Shot_Table.WRAuto = " & SqlChar(frmReportGenerate.sWRAuto)
   
   Set rcSet = New ADODB.Recordset    '.OpenRecordset(sSQL, dbOpenForwardOnly)
   rcSet.CursorLocation = adUseClient
   RWEB_Open
   rcSet.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSet.ActiveConnection = Nothing
   RWEB_Close
   
   mlCount = 0
   If rcSet.RecordCount > 0 Then mlCount = rcSet.Fields("ThisTotal").Value
   
   
   sSQL = "SELECT Count(Result) AS ThisTotal, Result FROM SWC_Shot_Table " _
      & " WHERE (SWC_Shot_Table.WRAuto = " & SqlChar(frmReportGenerate.sWRAuto) & ")" _
      & " GROUP BY Result"
   
   Set rcSet = New ADODB.Recordset    '.OpenRecordset(sSQL, dbOpenForwardOnly)
   rcSet.CursorLocation = adUseClient
   RWEB_Open
   rcSet.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rcSet.ActiveConnection = Nothing
   RWEB_Close
   
   ' Get number of Bought Shots
   rcSet.Filter = "(Result=" & SqlChar("Bought") & ")"
   mlBought = 0
   If rcSet.RecordCount > 0 Then mlBought = rcSet.Fields("ThisTotal").Value
   'prgBar.Value = 30
   
   'Next get the Misfires
   rcSet.Filter = "(Result=" & SqlChar("Misfire") & ")"
   mlMisfires = 0
   If rcSet.RecordCount > 0 Then mlMisfires = rcSet.Fields("ThisTotal").Value
   'prgBar.Value = 40
   
   'Next get the Lost in hole records
   rcSet.Filter = "(Result=" & SqlChar("Lost In Hole") & ")"
   mlLostinHole = 0
   If rcSet.RecordCount > 0 Then mlLostinHole = rcSet.Fields("ThisTotal").Value
   'prgBar.Value = 50
   
   
   'Next get total Rejected
   rcSet.Filter = "(Result=" & SqlChar("Rejected") & ")"
   mlRejected = 0
   If rcSet.RecordCount > 0 Then mlRejected = rcSet.Fields("ThisTotal").Value
   'prgBar.Value = 60
   
   'Next get total Empty
   rcSet.Filter = "(Result=" & SqlChar("Empty") & ")"
   mlEmpty = 0
   If rcSet.RecordCount > 0 Then mlEmpty = rcSet.Fields("ThisTotal").Value
   'prgBar.Value = 70
      
    
exit_sub:
   ReleaseObject rcSet
   RWEB_Close
   Exit Sub
  
err_handler:
  'LogError Err.Number, Err.Description, Me.Name & ".GetShotTotals"
  Resume exit_sub
  Resume Next 'exit_sub
              
End Sub


#If EarlyBind Then
   Public Sub SWC_ShotDescriptions(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub SWC_ShotDescriptions(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sSWCAuto As String
Dim sThisSWCAuto As String
Dim lBoldLen As Long
Dim lRowData As Long
Dim sngFluro As Single

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("SWC_Descriptions")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr


   sSQL = " SELECT S.SWCAuto,D.Lithology_PC, D.Descriptions, D.Fluorescence, D.Fluorescence_PC, S.Shot_Number,"
   sSQL = sSQL & "     S.SWC_Number, S.SWC_Depth, S.Shot_Type, S.Recovery_Length, LD.Long_Desc LithDesc,"
   sSQL = sSQL & "    LD1.Long_Desc QualDesc"
   sSQL = sSQL & " FROM  (((SWC_Descriptions_Table D INNER JOIN SWC_Shot_Table S ON D.SWCAuto = S.SWCAuto)"
   sSQL = sSQL & "    INNER JOIN LU_Litho_Dictionary LD ON D.Lithology = LD.Litho_Id)"
   sSQL = sSQL & "    LEFT OUTER JOIN LU_Litho_Dictionary LD1 ON D.Lithology_Qualifier = LD1.Litho_Id)"
   sSQL = sSQL & " WHERE S.WRAuto = " & SqlChar(frmReportGenerate.sWRAuto)
   sSQL = sSQL & " ORDER BY S.Shot_Number"
      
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
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 6)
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
         .Cells(5).Width = sngSectionWidth * (oLayer.CComponents(5).WidthPct / 100)
         .Cells(6).Width = sngSectionWidth - .Cells(1).Width - .Cells(2).Width - .Cells(3).Width - .Cells(4).Width - .Cells(5).Width
               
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
         
         With .Cells(5).Borders(wdBorderRight)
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
      
      frmReportGenerate.DataHeaderText "Shot No.", vbTable.Cell(lRow, 1).Range
      frmReportGenerate.DataHeaderText "SWC No", vbTable.Cell(lRow, 2).Range
      frmReportGenerate.DataHeaderText "SWC Depth", vbTable.Cell(lRow, 3).Range
      frmReportGenerate.DataHeaderText "Rec. Length", vbTable.Cell(lRow, 4).Range
      frmReportGenerate.DataHeaderText "Shot Type", vbTable.Cell(lRow, 5).Range
      frmReportGenerate.DataHeaderText "Lithology / Shows", vbTable.Cell(lRow, 6).Range
      
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 1).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 2).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("SWC_Shot_Table", "SWC_Depth") & ")", vbTable.Cell(lRow + 1, 3).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("SWC_Shot_Table", "Recovery_Length") & ")", vbTable.Cell(lRow + 1, 4).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 5).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRow + 1, 6).Range
      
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
         oRow.Cells(5).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
         
         frmReportGenerate.DataValueText "", oRow.Cells(6).Range
         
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
      
      sSWCAuto = ""
      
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
         
            
         sThisSWCAuto = rs.Fields("SWCAuto").Value
         
         If sSWCAuto <> sThisSWCAuto Then
            'If lRow <> lRowData Then
              'x vbTable.Rows(lRow - 1).range.ParagraphFormat.SpaceAfter = 8
            'End If
         
            'If Not IsNull(rs.Fields("Interval_Top_Depth").Value) Then
               'DataValueText rs.Fields("Lithology_pc").Value, vbTable.Cell(lRow, 2).Range
            If Not IsNull(rs.Fields("Shot_Number").Value) Then
               sTxt = rs.Fields("Shot_Number").Value
               
               'If Not (lRow = lRowData) Then
                  .Cells(1).Range.Text = sTxt
               'Else
               '   DataValueText sTxt, oRow.Cells(1).Range
               '   oRow.Cells(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               'End If
            End If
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
            If Not IsNull(rs.Fields("SWC_Number").Value) Then
               sTxt = rs.Fields("SWC_Number").Value
               .Cells(2).Range.Text = sTxt
            End If
            
            sTxt = Format(cu.getX("SWC_Shot_Table", "SWC_Depth", rs.Fields("SWC_Depth").Value), "0.0")
            .Cells(3).Range.Text = sTxt
            
            sTxt = Format(cu.getX("SWC_Shot_Table", "Recovery_Length", rs.Fields("Recovery_Length").Value), "0.0")
            .Cells(4).Range.Text = sTxt
         
            If Not IsNull(rs.Fields("Shot_Type").Value) Then
               sTxt = rs.Fields("Shot_Type").Value
               .Cells(5).Range.Text = sTxt
            End If
         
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
                  sTxt = sTxt & "Trace "
               Else
                  sTxt = sTxt & Format(rs.Fields("Lithology_pc").Value, "0") & "% "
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
         .Cells(6).Range.Text = sTxt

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
            
            oRow.Cells(6).Range.Text = sTxt
            'Else
            '   DataValueText sTxt, oRow.Cells(3).Range
            'End If
            
            'Set vbRange = oRow.Cells(3).Range
            'vbRange.End = vbRange.Start + lBoldLen
            'vbRange.Bold = True
            
            'oRow.Range.ParagraphFormat.SpaceAfter = 4
            
         End If
        End If
         sSWCAuto = sThisSWCAuto   'rs.Fields("CDAuto").Value
         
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

