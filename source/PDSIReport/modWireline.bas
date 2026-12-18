Attribute VB_Name = "modWireline"
Option Explicit


#If EarlyBind Then
   Public Sub WL_WellData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_WellData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_WellData")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp,Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM Wireline_Header_Table,tblSideTrack,LU_ContractorTypeLink,Well_Table,LU_MasterContractors" ',LU_Geodetic_Datum,LU_Geodetic_Ellipsoid"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
         sSQL = sSQL & " AND    Wireline_Header_Table.HoleID = tblSideTrack.HoleID"
         sSQL = sSQL & " AND    Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID"
         sSQL = sSQL & " AND    tblSideTrack.WellID = Well_Table.Seq"
         sSQL = sSQL & " AND    LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID"
         'sSQL = sSQL & " AND    Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID"
         'sSQL = sSQL & " AND    Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
      Else
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp,Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM"
         sSQL = sSQL & " ((((" '("
         sSQL = sSQL & " Wireline_Header_Table"
         sSQL = sSQL & " INNER JOIN tblSideTrack ON"
         sSQL = sSQL & "     Wireline_Header_Table.HoleID = tblSideTrack.HoleID)"
         sSQL = sSQL & " INNER JOIN LU_ContractorTypeLink ON"
         sSQL = sSQL & "     Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID)"
         sSQL = sSQL & " INNER JOIN Well_Table ON"
         sSQL = sSQL & "     tblSideTrack.WellID = Well_Table.Seq)"
         sSQL = sSQL & " INNER JOIN LU_MasterContractors ON"
         sSQL = sSQL & "     LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Datum ON"
         'sSQL = sSQL & "     Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Ellipsoid ON"
         'sSQL = sSQL & "     Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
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
      
      
'      DataHeaderText "Latitude:", vbTable.Cell(lRowData, 1).Range
'      DataHeaderText "Longitude:", vbTable.Cell(lRowData + 1, 1).Range
'      DataHeaderText "UTM Easting (m):", vbTable.Cell(lRowData + 2, 1).Range
'      DataHeaderText "UTM Northing (m):", vbTable.Cell(lRowData + 3, 1).Range
'      DataHeaderText "UTM Zone:", vbTable.Cell(lRowData + 4, 1).Range
'      DataHeaderText "Geodetic Datum:", vbTable.Cell(lRowData + 5, 1).Range
'      DataHeaderText "Geodetic Ellipsoid:", vbTable.Cell(lRowData + 6, 1).Range
'      DataHeaderText "Permit:", vbTable.Cell(lRowData + 7, 1).Range
'
'      DataHeaderText "Seismic Reference:", vbTable.Cell(lRowData, 3).Range
'      DataHeaderText "Rig:", vbTable.Cell(lRowData + 1, 3).Range
'      DataHeaderText "Permanent Datum:", vbTable.Cell(lRowData + 2, 3).Range
'      DataHeaderText "Rig RT to Datum:", vbTable.Cell(lRowData + 3, 3).Range
'      DataHeaderText "GL Elevation:", vbTable.Cell(lRowData + 4, 3).Range
'      DataHeaderText "Water Depth:", vbTable.Cell(lRowData + 5, 3).Range
'      DataHeaderText "", vbTable.Cell(lRowData + 6, 3).Range
'      DataHeaderText "", vbTable.Cell(lRowData + 7, 3).Range
      
      frmReportGenerate.DataHeaderText "Well Name:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Permit:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Latitude:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Longitude:", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Easting (m):", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Northing (m):", vbTable.Cell(lRowData + 5, 1).Range
      frmReportGenerate.DataHeaderText "UTM Zone:", vbTable.Cell(lRowData + 6, 1).Range
      frmReportGenerate.DataHeaderText "Geo. Datum:", vbTable.Cell(lRowData + 7, 1).Range
      frmReportGenerate.DataHeaderText "Ellipsoid:", vbTable.Cell(lRowData + 8, 1).Range
      
      frmReportGenerate.DataHeaderText "Suite:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Date 1st Log:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Date Last Log:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "Depth Ref.:", vbTable.Cell(lRowData + 3, 3).Range
      frmReportGenerate.DataHeaderText "Depth Ref. Elev.:", vbTable.Cell(lRowData + 4, 3).Range
      frmReportGenerate.DataHeaderText "Service Comp:", vbTable.Cell(lRowData + 5, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 6, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 7, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 8, 3).Range
      
      frmReportGenerate.DataHeaderText "Rig:", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "GL Elevation:", vbTable.Cell(lRowData + 1, 5).Range
      frmReportGenerate.DataHeaderText "Water Depth:", vbTable.Cell(lRowData + 2, 5).Range
      frmReportGenerate.DataHeaderText "Witnesses:", vbTable.Cell(lRowData + 3, 5).Range
      frmReportGenerate.DataHeaderText "Engineers:", vbTable.Cell(lRowData + 4, 5).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 5, 5).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 6, 4).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 7, 4).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 8, 4).Range
      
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
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Licence_Number").Value) Then
         sTxt = rsWell.Fields("Licence_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Lat_Deg").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Lat_Deg").Value), "000") & Chr$(176)
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Min").Value, "00") & "'"
         sTxt = sTxt & " " & Format(rsWell.Fields("Lat_Sec").Value, "00.000") & Chr$(34)
         If rsWell.Fields("Lat_Deg").Value < 0 Then
            sTxt = sTxt & " South"
         Else
            sTxt = sTxt & " North"
         End If

         'DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Long_Deg").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Long_Deg").Value), "000") & Chr$(176)
         sTxt = sTxt & " " & Format(rsWell.Fields("Long_Min").Value, "00") & "'"
         sTxt = sTxt & " " & Format(rsWell.Fields("Long_Sec").Value, "00.000") & Chr$(34)
         If rsWell.Fields("Long_Deg").Value < 0 Then
            sTxt = sTxt & " West"
         Else
            sTxt = sTxt & " East"
         End If
         'DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Easting").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Easting").Value), "###,##0.000")
         If rsWell.Fields("Easting").Value < 0 Then
            sTxt = sTxt & " W"
         Else
            sTxt = sTxt & " E"
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Northing").Value) Then
         sTxt = Format(Abs(rsWell.Fields("Northing").Value), "###,##0.000")
         If rsWell.Fields("Northing").Value < 0 Then
            sTxt = sTxt & " S"
         Else
            sTxt = sTxt & " N"
         End If
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("UTM_Zone").Value) Then
         sTxt = Format(rsWell.Fields("UTM_Zone").Value, "0")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Datum_ID").Value) Then
         sTxt = frmReportGenerate.GetDatum(rsWell.Fields("Datum_ID").Value)
         'sTxt = rsWell.Fields("Geodetic_Datum").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 7, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Ellipsoid_ID").Value) Then
         sTxt = frmReportGenerate.GetElipsoid(rsWell.Fields("Ellipsoid_ID").Value)
         'sTxt = rsWell.Fields("Ellipsoid").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 8, 2).Range
      
      '=========================================================
      sTxt = ""
      If Not IsNull(rsWell.Fields("Suite").Value) Then
         sTxt = rsWell.Fields("Suite").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_Start").Value) Then
         sTxt = Format(rsWell.Fields("Date_Start").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_End").Value) Then
         sTxt = Format(rsWell.Fields("Date_End").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Depth_Ref").Value) Then
         sTxt = rsWell.Fields("Depth_Ref").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Rig_RT_above_Datum").Value) Then
         sTxt = Format(cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell.Fields("Rig_RT_above_Datum").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("ContractorName").Value) Then
         sTxt = rsWell.Fields("ContractorName").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 4).Range

      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 6, 3).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 7, 3).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 8, 3).Range

      '=========================================================
      sTxt = ""
      If Not IsNull(rsWell.Fields("Rig_Name").Value) Then
         sTxt = rsWell.Fields("Rig_Name").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 6).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("GL_Elevation").Value) Then
         sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("GL_Elevation").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 6).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Water_Depth").Value) Then
         sTxt = Format(cu.getX("Well_Table", "GL_Elevation", rsWell.Fields("Water_Depth").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 6).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Witnesses").Value) Then
         sTxt = rsWell.Fields("Witnesses").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 6).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Engineers").Value) Then
         sTxt = rsWell.Fields("Engineers").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 6).Range
      
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 5, 5).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 6, 4).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 7, 4).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 8, 4).Range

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
   Public Sub WL_SuiteData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_SuiteData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_SuiteData")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp,Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM Wireline_Header_Table,tblSideTrack,LU_ContractorTypeLink,Well_Table,LU_MasterContractors" ',LU_Geodetic_Datum,LU_Geodetic_Ellipsoid"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
         sSQL = sSQL & " AND    Wireline_Header_Table.HoleID = tblSideTrack.HoleID"
         sSQL = sSQL & " AND    Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID"
         sSQL = sSQL & " AND    tblSideTrack.WellID = Well_Table.Seq"
         sSQL = sSQL & " AND    LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID"
         'sSQL = sSQL & " AND    Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID"
         'sSQL = sSQL & " AND    Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
      Else
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp, Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM"
         sSQL = sSQL & " ((((" '("
         sSQL = sSQL & " Wireline_Header_Table"
         sSQL = sSQL & " INNER JOIN tblSideTrack ON"
         sSQL = sSQL & "     Wireline_Header_Table.HoleID = tblSideTrack.HoleID)"
         sSQL = sSQL & " INNER JOIN LU_ContractorTypeLink ON"
         sSQL = sSQL & "     Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID)"
         sSQL = sSQL & " INNER JOIN Well_Table ON"
         sSQL = sSQL & "     tblSideTrack.WellID = Well_Table.Seq)"
         sSQL = sSQL & " INNER JOIN LU_MasterContractors ON"
         sSQL = sSQL & "     LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Datum ON"
         'sSQL = sSQL & "     Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Ellipsoid ON"
         'sSQL = sSQL & "     Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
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
      
      
      frmReportGenerate.DataHeaderText "Suite", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Service Company", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Date 1st Log", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Date Last Log", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Depth Ref", vbTable.Cell(lRowData + 4, 1).Range
      
      frmReportGenerate.DataHeaderText "Hole Size", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Total Depth", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Witnesses", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "Engineers", vbTable.Cell(lRowData + 3, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 4, 3).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Suite").Value) Then
         sTxt = rsWell.Fields("Suite").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("ContractorName").Value) Then
         sTxt = rsWell.Fields("ContractorName").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_Start").Value) Then
         sTxt = Format(rsWell.Fields("Date_Start").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_End").Value) Then
         sTxt = Format(rsWell.Fields("Date_End").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Depth_Ref").Value) Then
         sTxt = rsWell.Fields("Depth_Ref").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      'HoleSize
      sTxt = ""
      If Not IsNull(rsWell.Fields("Bit_Size").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Bit_Size", rsWell.Fields("Bit_Size").Value), "0.000") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range
      
      'TotalDepth
      sTxt = ""
      If Not IsNull(rsWell.Fields("Loggers_Depth").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Loggers_Depth", rsWell.Fields("Loggers_Depth").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range
      
      'Witnesses
      sTxt = ""
      If Not IsNull(rsWell.Fields("Witnesses").Value) Then
         sTxt = rsWell.Fields("Witnesses").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range
      
      'Engineers
      sTxt = ""
      If Not IsNull(rsWell.Fields("Engineers").Value) Then
         sTxt = rsWell.Fields("Engineers").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range
      
      'Empty
      'frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 4, 4).Range
      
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
   Public Sub WL_HoleData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_HoleData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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

   On Error GoTo err_handler
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_HoleData")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp,Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM Wireline_Header_Table,tblSideTrack,LU_ContractorTypeLink,Well_Table,LU_MasterContractors" ',LU_Geodetic_Datum,LU_Geodetic_Ellipsoid"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
         sSQL = sSQL & " AND    Wireline_Header_Table.HoleID = tblSideTrack.HoleID"
         sSQL = sSQL & " AND    Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID"
         sSQL = sSQL & " AND    tblSideTrack.WellID = Well_Table.Seq"
         sSQL = sSQL & " AND    LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID"
         'sSQL = sSQL & " AND    Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID"
         'sSQL = sSQL & " AND    Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
      Else
         sSQL = " SELECT Wireline_Header_Table.WHAuto, Wireline_Header_Table.Suite,Wireline_Header_Table.Depth_Ref, Wireline_Header_Table.Date_Start,"
         sSQL = sSQL & " Wireline_Header_Table.Date_End,Wireline_Header_Table.Engineers,Wireline_Header_Table.Witnesses,"
         sSQL = sSQL & " Wireline_Header_Table.Bit_Size,Wireline_Header_Table.Drillers_Depth,Wireline_Header_Table.Loggers_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Survey_Type, Wireline_Header_Table.Surface_Temp,Wireline_Header_Table.Sea_Bed_Temp,"
         sSQL = sSQL & " Wireline_Header_Table.Max_BHT_Temp, Wireline_Header_Table.Max_Deviation, Wireline_Header_Table.Deviation_Depth,"
         sSQL = sSQL & " Wireline_Header_Table.Hole_Problems, Wireline_Header_Table.Comments,"
         sSQL = sSQL & " Well_Table.Well, Well_Table.Contract_Operator,Well_Table.Licence_Number, Well_Table.Easting, Well_Table.Northing,"
         sSQL = sSQL & " Well_Table.UTM_Zone, Well_Table.Rig_RT_above_Datum, Well_Table.GL_Elevation, Well_Table.Water_Depth,"
         sSQL = sSQL & " Well_Table.Rig_Name, Well_Table.Lat_Deg, Well_Table.Lat_Min,"
         sSQL = sSQL & " Well_Table.Lat_Sec, Well_Table.Long_Deg, Well_Table.Long_Min, Well_Table.Long_Sec,"
         sSQL = sSQL & " LU_MasterContractors.ContractorName, " 'LU_Geodetic_Datum.Geodetic_Datum, LU_Geodetic_Ellipsoid.Ellipsoid"
         sSQL = sSQL & " Datum_ID, Ellipsoid_ID"
         sSQL = sSQL & " ,tblSidetrack.WellType "
         sSQL = sSQL & " FROM"
         sSQL = sSQL & " ((((" '("
         sSQL = sSQL & " Wireline_Header_Table"
         sSQL = sSQL & " INNER JOIN tblSideTrack ON"
         sSQL = sSQL & "     Wireline_Header_Table.HoleID = tblSideTrack.HoleID)"
         sSQL = sSQL & " INNER JOIN LU_ContractorTypeLink ON"
         sSQL = sSQL & "     Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID)"
         sSQL = sSQL & " INNER JOIN Well_Table ON"
         sSQL = sSQL & "     tblSideTrack.WellID = Well_Table.Seq)"
         sSQL = sSQL & " INNER JOIN LU_MasterContractors ON"
         sSQL = sSQL & "     LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Datum ON"
         'sSQL = sSQL & "     Well_Table.Datum_ID = LU_Geodetic_Datum.Datum_ID)"
         'sSQL = sSQL & " INNER JOIN LU_Geodetic_Ellipsoid ON"
         'sSQL = sSQL & "     Well_Table.Ellipsoid_ID = LU_Geodetic_Ellipsoid.Ellipsoid_ID"
         sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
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
      
      
      frmReportGenerate.DataHeaderText "Hole Size:", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Driller's Depth:", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Logger's Depth:", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Survey Type:", vbTable.Cell(lRowData + 3, 1).Range
      
      frmReportGenerate.DataHeaderText "Seabed Temp:", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Surface Temp:", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "Max BHT:", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 3, 3).Range
      
      frmReportGenerate.DataHeaderText "Max Hole Dev:", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Max Dev Depth:", vbTable.Cell(lRowData + 1, 5).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 2, 5).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 3, 4).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Bit_Size").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Bit_Size", rsWell.Fields("Bit_Size").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Drillers_Depth").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Drillers_Depth", rsWell.Fields("Drillers_Depth").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Loggers_Depth").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Loggers_Depth", rsWell.Fields("Loggers_Depth").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Survey_Type").Value) Then
         sTxt = rsWell.Fields("Survey_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      
      
      '=========================================================
      sTxt = ""
      If Not IsNull(rsWell.Fields("Sea_Bed_Temp").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Sea_Bed_Temp", rsWell.Fields("Sea_Bed_Temp").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Surface_Temp").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Surface_Temp", rsWell.Fields("Surface_Temp").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Max_BHT_Temp").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Max_BHT_Temp", rsWell.Fields("Max_BHT_Temp").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 3, 3).Range

      '=========================================================
      sTxt = ""
      If Not IsNull(rsWell.Fields("Max_Deviation").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Max_Deviation", rsWell.Fields("Max_Deviation").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 6).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Deviation_Depth").Value) Then
         sTxt = Format(cu.getX("Wireline_Header_Table", "Deviation_Depth", rsWell.Fields("Deviation_Depth").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 6).Range
      
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 2, 5).Range
      frmReportGenerate.DataValueText "", vbTable.Cell(lRowData + 3, 4).Range

      'Hole Problems
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Hole_Problems").Value) Then
         sTxt = rsWell.Fields("Hole_Problems").Value
      End If
      frmReportGenerate.DataValueText "Hole Problems: " & sTxt, vbTable.Cell(lRow, 1).Range
      
      Set vbRange = vbTable.Cell(lRow, 1).Range
      'vbRange.Start = vbRange.End - 1
      vbRange.End = vbRange.Start + Len("Hole Problems:")
      vbRange.Bold = True
      
      'Comments
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      
      Set vbRange = vbTable.Range
      vbRange.Start = vbRange.End
      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      lRow = lRow + 1
      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Comments").Value) Then
         sTxt = rsWell.Fields("Comments").Value
      End If
      frmReportGenerate.DataValueText "Comments: " & sTxt, vbTable.Cell(lRow, 1).Range
      
      Set vbRange = vbTable.Cell(lRow, 1).Range
      'vbRange.Start = vbRange.End - 1
      vbRange.End = vbRange.Start + Len("Comments:")
      vbRange.Bold = True
      

      'Border the data
      '================
      
      'Hole Data
      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      vbRange.End = vbTable.Rows(lRow - 4).Range.End
      frmReportGenerate.Border vbRange
      
      'Hole Probs
      vbRange.Start = vbTable.Cell(lRow - 2, 1).Range.Start
      vbRange.End = vbTable.Cell(lRow - 2, 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Comments
      vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
      vbRange.End = vbTable.Cell(lRow, 1).Range.End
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
   Public Sub WL_Operations(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
   Dim oRow As Word.Row
#Else
   Public Sub WL_Operations(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
   Dim oRow As Object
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

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_Operations")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   RWEB_Open
   
   sRigRTAboveDatum = 0

      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Wireline_Ops_Table.Event_Date_Time_From,Wireline_Ops_Table.Event_Time_From,"
         sSQL = sSQL & " Wireline_Ops_Table.Event_Time_To, Wireline_Ops_Table.Elapsed_Time,"
         sSQL = sSQL & " Wireline_Ops_Table.Event_Description OpsEvent, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Number,"
         sSQL = sSQL & " Wireline_Run_Table.Tool_String, Wireline_Run_Table.Seq, Wireline_Event_Codes.Event_Description,"
         sSQL = sSQL & " Wireline_Log_Codes.Log_Description "
         sSQL = sSQL & " FROM Wireline_Ops_Table,Wireline_Run_Table,Wireline_Event_Codes,Wireline_Log_Codes" ',Wireline_Header_Table"
         sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
         sSQL = sSQL & " AND    Wireline_Ops_Table.WRAuto = Wireline_Run_Table.WRAuto"
         sSQL = sSQL & " AND    Wireline_Ops_Table.WEAuto = Wireline_Event_Codes.WEAuto"
         sSQL = sSQL & " AND    Wireline_Event_Codes.LCAuto = Wireline_Log_Codes.LCAuto"
      Else
         sSQL = sSQL & " SELECT Wireline_Ops_Table.Event_Date_Time_From,Wireline_Ops_Table.Event_Time_From,"
         sSQL = sSQL & " Wireline_Ops_Table.Event_Time_To, Wireline_Ops_Table.Elapsed_Time,"
         sSQL = sSQL & " Wireline_Ops_Table.Event_Description OpsEvent, Wireline_Run_Table.WRAuto, Wireline_Run_Table.Run_Number,"
         sSQL = sSQL & " Wireline_Run_Table.Tool_String, Wireline_Run_Table.Seq, Wireline_Event_Codes.Event_Description,"
         sSQL = sSQL & " Wireline_Log_Codes.Log_Description"
         sSQL = sSQL & " FROM"
         sSQL = sSQL & " (((Wireline_Ops_Table INNER JOIN Wireline_Run_Table ON"
         sSQL = sSQL & "     Wireline_Ops_Table.WRAuto = Wireline_Run_Table.WRAuto)"
         sSQL = sSQL & " INNER JOIN Wireline_Event_Codes ON"
         sSQL = sSQL & "     Wireline_Ops_Table.WEAuto = Wireline_Event_Codes.WEAuto)"
         sSQL = sSQL & " INNER JOIN Wireline_Log_Codes ON"
         sSQL = sSQL & "     Wireline_Event_Codes.LCAuto = Wireline_Log_Codes.LCAuto)"
         sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto=" & SqlChar(frmReportGenerate.sWHAuto) '"C2E03081-22A7-4248-BA14-2CB589481622")
      End If
      
      sSQL = sSQL & " ORDER BY Wireline_Run_Table.Seq ASC,Event_Date_Time_From ASC,Event_Time_From ASC"
      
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
'      vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
'      vbRange.End = vbTable.Range.End
'      frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Date", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Time From", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Time To", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Elapsed Time" & " (" & cu.Label("Wireline_Ops_Table", "Elapsed_Time") & ")", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Cumm. Time" & " (" & cu.Label("Wireline_Ops_Table", "Elapsed_Time") & ")", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Logging Code", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Event Description", vbTable.Cell(lRowData, 7).Range

   bNewRun = True
   sCurRunID = ""
   sCurDate = ""
   bFirstRow = True
   
   sngTotalElapsed = 0
   sngCumTotalElapsed = 0
   
   Do While Not rsWell.EOF
         
         vbTable.Rows.Add
         lRow = lRow + 1
         
         If rsWell.Fields("WRAuto").Value <> sCurRunID Then
            
            If Not bFirstRow Then
               
               sngTotalElapsed = 0
               
               'Border Run Number
               vbRange.Start = vbTable.Rows(lRowData - 1).Range.Start
               vbRange.End = vbTable.Rows(lRowData - 1).Range.End
               frmReportGenerate.Border vbRange
               
               'Border the data
               Set vbRange = vbTable.Range
               vbRange.Start = vbTable.Rows(lRowData).Range.Start
               vbRange.End = vbTable.Rows(lRow - 1).Range.End
               frmReportGenerate.Border vbRange
               
'               'If Not (vbTable Is Nothing) Then
'                  Set vbRange = vbTable.Range
'                  vbRange.Start = vbRange.End
'               'End If
'               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               vbTable.Rows.Add
               lRow = lRow + 1
'               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               vbTable.Rows(lRow - 1).Cells.Merge
               sTxt = "Cumulative Run Time (Hrs):  " & Format(sngCumTotalElapsed, "0.00")
               frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow - 1, 1).Range
               
               Set vbRange = vbTable.Cell(lRow - 1, 1).Range
               vbRange.End = vbRange.Start + Len("Cumulative Run Time (Hrs):")
               vbRange.Bold = True
               
               vbTable.Cell(lRow - 1, 1).Range.Paragraphs(1).Alignment = wdAlignParagraphRight
            
               'Border the total
               vbRange.Start = vbTable.Rows(lRow - 1).Range.Start
               vbRange.End = vbTable.Rows(lRow - 1).Range.End
               frmReportGenerate.Border vbRange
            
               'Add separator
'               Set vbRange = vbTable.Range
'               vbRange.Start = vbRange.End
'               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
               vbTable.Rows.Add
               lRow = lRow + 1
'               vbTable.Cell(lRow, 1).Width = sngSectionWidth
               
               vbTable.Rows(lRow).Range.Borders(wdBorderTop).Visible = False 'True
               
               'lRowData = lRow
               
            End If
            
            'bFirstRow = True
            
            sCurDate = ""
            sCurRunID = rsWell.Fields("WRAuto").Value
            bNewRun = True
'            If Not (vbTable Is Nothing) Then
'               Set vbRange = vbTable.Range
'               vbRange.Start = vbRange.End
'            End If
            'Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
            vbTable.Rows.Add
            lRow = lRow + 1
            'vbTable.Cell(lRow, 1).Width = sngSectionWidth
            vbTable.Rows(lRow - 1).Cells.Merge
            sTxt = "Run Number:  " & rsWell.Fields("Run_Number").Value & "  " & rsWell.Fields("Tool_String").Value
            frmReportGenerate.DataHeaderText sTxt, vbTable.Cell(lRow - 1, 1).Range
         
'            vbRange.Start = vbTable.Rows(lRow - 1).Range.Start
'            vbRange.End = vbTable.Rows(lRow - 1).Range.End
'            frmReportGenerate.Border vbRange
            lRowData = lRow
            
            bNewRun = False
         End If
         
''         If Not (vbTable Is Nothing) Then
''            Set vbRange = vbTable.Range
''            vbRange.Start = vbRange.End
''         End If
         
'         If Not bFirstRow Then
'            vbTable.Rows.Add
'            vbTable.Cell(lRow, 1).Select
'            'vbRange.Insert
'            'frmReportGenerate.vbWord.selection.InsertRowsBelow (1)
'            vbWord.Selection.InsertRowsBelow (1)
'         Else
'            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 7)
'         End If
         
'         lRow = lRow + 1
      
'         If bNewRun Then
'            bNewRun = False
'            'Border the data
'            vbRange.Start = vbTable.Rows(lRow - 1).Range.Start
'            vbRange.End = vbTable.Rows(lRow - 1).Range.End
'            frmReportGenerate.Border vbRange
'            lRowData = lRow
'         End If
         
         If bFirstRow Then
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 1).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 2).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 3).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 4).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 5).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 6).Range
            frmReportGenerate.DataValueText "", vbTable.Cell(lRow, 7).Range
'            vbTable.Cell(lRow, 1).Width = vbTable.Cell(1, 1).Width
'            vbTable.Cell(lRow, 2).Width = vbTable.Cell(1, 2).Width
'            vbTable.Cell(lRow, 3).Width = vbTable.Cell(1, 3).Width
'            vbTable.Cell(lRow, 4).Width = vbTable.Cell(1, 4).Width
'            vbTable.Cell(lRow, 5).Width = vbTable.Cell(1, 5).Width
'            vbTable.Cell(lRow, 6).Width = vbTable.Cell(1, 6).Width
'            vbTable.Cell(lRow, 7).Width = vbTable.Cell(1, 7).Width
            bFirstRow = False
         End If
         
         'sTxt = ""
         If Not IsNull(rsWell.Fields("Event_Date_Time_From").Value) Then
            sTxt = Format(rsWell.Fields("Event_Date_Time_From").Value, "dd-Mmm-yyyy")
            If sTxt <> sCurDate Then
               sCurDate = sTxt
               vbTable.Cell(lRow, 1).Range.Text = sTxt
            'Else
            '   sTxt = ""
            End If
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range
   
         'sTxt = ""
         If Not IsNull(rsWell.Fields("Event_Time_From").Value) Then
            sTxt = Format(rsWell.Fields("Event_Time_From").Value, "Hh:Nn")
            vbTable.Cell(lRow, 2).Range.Text = sTxt
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
         'sTxt = ""
         If Not IsNull(rsWell.Fields("Event_Time_To").Value) Then
            sTxt = Format(rsWell.Fields("Event_Time_To").Value, "Hh:Nn")
            vbTable.Cell(lRow, 3).Range.Text = sTxt
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 3).Range
   
         'sTxt = ""
         sngElapsed = 0
         If Not IsNull(rsWell.Fields("Elapsed_Time").Value) Then
            sngElapsed = cu.getX("Wireline_Ops_Table", "Elapsed_Time", rsWell.Fields("Elapsed_Time").Value)
            sngTotalElapsed = sngTotalElapsed + sngElapsed
            sngCumTotalElapsed = sngCumTotalElapsed + sngElapsed
            
            sTxt = Format(sngElapsed, "0.00")
            vbTable.Cell(lRow, 4).Range.Text = sTxt
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         
         sTxt = Format(sngTotalElapsed, "0.00")
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 5).Range
         vbTable.Cell(lRow, 5).Range.Text = sTxt
   
         'sTxt = ""
         If Not IsNull(rsWell.Fields("Log_Description").Value) Then
            sTxt = rsWell.Fields("Log_Description").Value
            vbTable.Cell(lRow, 6).Range.Text = sTxt
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 6).Range
         
         'sTxt = ""
         If Not IsNull(rsWell.Fields("OpsEvent").Value) Then
            sTxt = rsWell.Fields("OpsEvent").Value
            vbTable.Cell(lRow, 7).Range.Text = sTxt
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 7).Range
         
         DoEvents
      
         rsWell.MoveNext
   Loop
      
   If Not bFirstRow Then
      
      'Border Run Number
      vbRange.Start = vbTable.Rows(lRowData - 1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      'vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange
      
      'If Not (vbTable Is Nothing) Then
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
      'End If
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
      vbTable.Rows.Add
      lRow = lRow + 1
'      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      vbTable.Rows(lRow).Cells.Merge
      sTxt = "Cumulative Run Time (Hrs):  " & Format(sngCumTotalElapsed, "0.00")
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range
      
      Set vbRange = vbTable.Cell(lRow, 1).Range
      vbRange.End = vbRange.Start + Len("Cumulative Run Time (Hrs):")
      vbRange.Bold = True
      
      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = 2 'wdAlignParagraphRight
   
      'Add separator
'      Set vbRange = vbTable.Range
'      vbRange.Start = vbRange.End
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'      lRow = lRow + 1
'      vbTable.Cell(lRow, 1).Width = sngSectionWidth
      
      
      'Border the total
      vbRange.Start = vbTable.Rows(lRow).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange
      'lRowData = lRow
      
   End If
      
   vbTable.Rows(1).HeadingFormat = True
      
      
'   'Border the data
'   vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
'   vbRange.End = vbTable.Range.End
'   frmReportGenerate.Border vbRange
'
'   'Border the heading
   vbRange.Start = vbTable.Cell(1, 1).Range.Start
   vbRange.End = vbTable.Rows(1).Range.End
   frmReportGenerate.Border vbRange
      
      
exit_sub:
   ReleaseObject vbTable
   ReleaseObject oRow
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
   Public Sub WL_Casing(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_Casing(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim sngDrillShoeDepth As Single
Dim sCasingFilter As String
Dim lvar As Long

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_Casing")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sngDrillShoeDepth = 0
   If frmReportGenerate.sWHAuto <> "" Then
      sSQL = "SELECT Drillers_Shoe_Depth FROM Wireline_Header_Table WHERE WHAuto=" & SqlChar(frmReportGenerate.sWHAuto)
      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close
      
      If rsWell.State = adStateOpen Then
         If Not rsWell.EOF Then
            If Not IsNull(rsWell.Fields("Drillers_Shoe_Depth").Value) Then
               sngDrillShoeDepth = rsWell.Fields("Drillers_Shoe_Depth").Value
            End If
         End If
      End If
   End If
   ReleaseObject rsWell

   sRigRTAboveDatum = 0
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Well_Casing_Table.String, Well_Casing_Table.Shoe, Well_Casing_Table.Weight, "
         sSQL = sSQL & "     Well_Casing_Table.Casing_ID, Well_Casing_Table.Casing_OD, Well_Casing_Table.Hole_Size, "
         sSQL = sSQL & "     Well_Casing_Table.Shoe_Depth_TVDRT, Well_Table.Seq "
         sSQL = sSQL & " FROM Well_Casing_Table, tblSideTrack, Well_Table "
         sSQL = sSQL & " WHERE Well_Table.Seq=" & SqlChar(g_WellID)
         sSQL = sSQL & " AND   tblSideTrack.WellID = Well_Table.Seq"
         sSQL = sSQL & " AND   Well_Casing_Table.HoleID = tblSideTrack.HoleID"
      Else
         sSQL = sSQL & " SELECT Well_Casing_Table.String, Well_Casing_Table.Shoe, Well_Casing_Table.Weight, "
         sSQL = sSQL & "     Well_Casing_Table.Casing_ID, Well_Casing_Table.Casing_OD, Well_Casing_Table.Hole_Size, "
         sSQL = sSQL & "     Well_Casing_Table.Shoe_Depth_TVDRT, Well_Table.Seq "
         sSQL = sSQL & " FROM (Well_Casing_Table INNER JOIN tblSideTrack tblSideTrack ON "
         sSQL = sSQL & "         Well_Casing_Table.HoleID = tblSideTrack.HoleID)"
         sSQL = sSQL & "     INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq"
         sSQL = sSQL & " WHERE Well_Table.Seq=" & SqlChar(g_WellID)
      End If
        
      sCasingFilter = ""
      If UBound(g_ParentHoles, 2) > 0 Then
          For lvar = 1 To UBound(g_ParentHoles, 2)
              sCasingFilter = sCasingFilter & " OR Well_Casing_Table.HoleID=" & SqlChar(g_ParentHoles(1, lvar))
                  '& " AND {Well_Casing_Table.Shoe} <= " & fLastCasing & ")"
          Next
      End If
      '"  OR Well_Casing_Table.HoleID = " & SqlChar("{03B66611-7A7C-4AA2-AB86-2657A42F4A9E}")
      sSQL = sSQL & sCasingFilter
      sSQL = sSQL & " AND   Well_Casing_Table.Shoe <= " & sngDrillShoeDepth
      
      'sSQL = sSQL & " ORDER BY Wireline_Run_Table.Seq ASC,Event_Date_Time_From ASC,Event_Time_From ASC"
      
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
      'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      'vbRange.End = vbTable.Range.End
      'frmReportGenerate.Border vbRange
      
      
      frmReportGenerate.DataHeaderText "Casing String", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Shoe Depth", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Shoe Depth", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Casing OD", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Casing ID", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Weight", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Hole Size", vbTable.Cell(lRowData, 7).Range

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe") & "MDRT)", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Shoe_Depth_TVDRT") & "TVDRT)", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Casing_OD") & ")", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Casing_ID") & ")", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Weight") & ")", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label("Well_Casing_Table", "Hole_Size") & ")", vbTable.Cell(lRowData, 7).Range
      
   bNewRun = True
   sCurRunID = ""
   sCurDate = ""
   bFirstRow = True
   
   sngTotalElapsed = 0
   sngCumTotalElapsed = 0
   
   Do While Not rsWell.EOF
         
'         If rsWell.Fields("WRAuto").Value <> sCurRunID Then
'
'            If Not bFirstRow Then
'
'               sngTotalElapsed = 0
'
'               'Border the data
'               vbRange.Start = vbTable.Rows(lRowData).Range.Start
'               vbRange.End = vbTable.Rows(lRow).Range.End
'               frmReportGenerate.Border vbRange
'
'               'If Not (vbTable Is Nothing) Then
'                  Set vbRange = vbTable.Range
'                  vbRange.Start = vbRange.End
'               'End If
'               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'               lRow = lRow + 1
'               vbTable.Cell(lRow, 1).Width = sngSectionWidth
'               frmReportGenerate.DataValueText "Cumulative Run Time (Hrs):  " & Format(sngCumTotalElapsed, "0.00"), vbTable.Cell(lRow, 1).Range
'
'               Set vbRange = vbTable.Cell(lRow, 1).Range
'               vbRange.End = vbRange.Start + Len("Cumulative Run Time (Hrs):")
'               vbRange.Bold = True
'
'               vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = 2 'wdAlignParagraphRight
'
'               'Add separator
'               Set vbRange = vbTable.Range
'               vbRange.Start = vbRange.End
'               Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'               lRow = lRow + 1
'               vbTable.Cell(lRow, 1).Width = sngSectionWidth
'
'
'               'Border the total
'               vbRange.Start = vbTable.Rows(lRow - 1).Range.Start
'               vbRange.End = vbTable.Rows(lRow - 1).Range.End
'               frmReportGenerate.Border vbRange
'               'lRowData = lRow
'
'            End If
'
'            bFirstRow = True
'
'            sCurRunID = rsWell.Fields("WRAuto").Value
'            bNewRun = True
'            If Not (vbTable Is Nothing) Then
'               Set vbRange = vbTable.Range
'               vbRange.Start = vbRange.End
'            End If
'            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'            lRow = lRow + 1
'            vbTable.Cell(lRow, 1).Width = sngSectionWidth
'            frmReportGenerate.DataHeaderText "Run Number:  " & rsWell.Fields("Run_Number").Value & "  " & rsWell.Fields("Tool_String").Value, vbTable.Cell(lRow, 1).Range
'         End If
         
         If Not (vbTable Is Nothing) Then
            Set vbRange = vbTable.Range
            vbRange.Start = vbRange.End
         End If
         
         If Not bFirstRow Then
            'vbTable.Cell(lRow, 1).Select
            'vbRange.Insert
            'vbWord.Selection.InsertRowsBelow (1)
            vbTable.Rows.Add
         Else
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 7)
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
            vbTable.Cell(lRow, 1).Width = vbTable.Cell(1, 1).Width
            vbTable.Cell(lRow, 2).Width = vbTable.Cell(1, 2).Width
            vbTable.Cell(lRow, 3).Width = vbTable.Cell(1, 3).Width
            vbTable.Cell(lRow, 4).Width = vbTable.Cell(1, 4).Width
            vbTable.Cell(lRow, 5).Width = vbTable.Cell(1, 5).Width
            vbTable.Cell(lRow, 6).Width = vbTable.Cell(1, 6).Width
            vbTable.Cell(lRow, 7).Width = vbTable.Cell(1, 7).Width
         End If
         bFirstRow = False
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("String").Value) Then
            sTxt = rsWell.Fields("String").Value
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Shoe").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Shoe", rsWell.Fields("Shoe").Value), "0.0")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Shoe_Depth_TVDRT").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Shoe_Depth_TVDRT", rsWell.Fields("Shoe_Depth_TVDRT").Value), "0.0")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 3).Range
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Casing_OD").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Casing_OD", rsWell.Fields("Casing_OD").Value), "0.000")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Casing_ID").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Casing_ID", rsWell.Fields("Casing_ID").Value), "0.000")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 5).Range
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Weight").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Weight", rsWell.Fields("Weight").Value), "0.00")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 6).Range
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Hole_Size").Value) Then
            sTxt = Format(cu.getX("Well_Casing_Table", "Hole_Size", rsWell.Fields("Hole_Size").Value), "0.000")
         End If
         frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 7).Range
         
         rsWell.MoveNext
   Loop
      
'   If Not bFirstRow Then
      
      'Border the header
      vbRange.Start = vbTable.Rows(1).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange
      
'      'If Not (vbTable Is Nothing) Then
'         Set vbRange = vbTable.Range
'         vbRange.Start = vbRange.End
'      'End If
'      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
'      lRow = lRow + 1
'      vbTable.Cell(lRow, 1).Width = sngSectionWidth
'      frmReportGenerate.DataValueText "Cumulative Run Time (Hrs):  " & Format(sngCumTotalElapsed, "0.00"), vbTable.Cell(lRow, 1).Range
'
'      Set vbRange = vbTable.Cell(lRow, 1).Range
'      vbRange.End = vbRange.Start + Len("Cumulative Run Time (Hrs):")
'      vbRange.Bold = True
'
'      vbTable.Cell(lRow, 1).Range.Paragraphs(1).Alignment = 2 'wdAlignParagraphRight
'
'      'Add separator
''      Set vbRange = vbTable.Range
''      vbRange.Start = vbRange.End
''      Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, 1)
''      lRow = lRow + 1
''      vbTable.Cell(lRow, 1).Width = sngSectionWidth
'
'
'      'Border the total
'      vbRange.Start = vbTable.Rows(lRow).Range.Start
'      vbRange.End = vbTable.Rows(lRow).Range.End
'      frmReportGenerate.Border vbRange
'      'lRowData = lRow
      
'   End If
      
   'vbTable.Rows(1).HeadingFormat = True
      
      
'   'Border the data
'   vbRange.Start = vbTable.Cell(lRow, 1).Range.Start
'   vbRange.End = vbTable.Range.End
'   frmReportGenerate.Border vbRange
'
'   'Border the heading
'   vbRange.Start = vbTable.Cell(1, 1).Range.Start
'   vbRange.End = vbTable.Rows(1).Range.End
'   frmReportGenerate.Border vbRange
      
      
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
   Public Sub WL_WaterBaseMud(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_WaterBaseMud(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_WaterBaseMud")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Weight, Mud_KCl_pc, Mud_Chlorides, Mud_Barite_pc, "
         sSQL = sSQL & "     Date_Time_Circ_Stopped, Circ_Time, Rm, Rmf, Rmc, Rm_Temp, Rmf_Temp, Rmc_Temp "
         sSQL = sSQL & " FROM Wireline_Mud_Table "
         sSQL = sSQL & " WHERE Wireline_Mud_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " AND Mud_Type = 'W' "
         sSQL = sSQL & " ORDER BY Date_Mud_Check"
      Else
         sSQL = sSQL & " SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Weight, Mud_KCl_pc, Mud_Chlorides, Mud_Barite_pc, "
         sSQL = sSQL & "     Date_Time_Circ_Stopped, Circ_Time, Rm, Rmf, Rmc, Rm_Temp, Rmf_Temp, Rmc_Temp "
         sSQL = sSQL & " FROM Wireline_Mud_Table "
         sSQL = sSQL & " WHERE Wireline_Mud_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " AND Mud_Type = 'W' "
         sSQL = sSQL & " ORDER BY Date_Mud_Check"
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
      
      
      frmReportGenerate.DataHeaderText "Date Mud Check", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Date Time Circ Stopped", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Circ Time", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Mud Type", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "MW", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "KCl", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Cl", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "Barite", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "Rmf", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "Rm", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "Rmc", vbTable.Cell(lRowData, 11).Range

            With vbTable
               With .Cell(lRowData, 1)
               '.Cell(lRowData, 1).LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 2)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 3)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 4)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 5)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 6)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 7)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 8)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 9)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 10)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 11)
                  .LeftPadding = 0
                  .RightPadding = 0
               End With
               
               .Rows(lRowData).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "Wireline_Mud_Table"
      
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Circ_Time") & ")", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_Weight") & ")", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_KCl_PC") & ")", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_Chlorides") & ")", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_Barite_PC") & ")", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Rmf") & ")", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Rm") & ")", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Rmc") & ")", vbTable.Cell(lRowData, 11).Range
      
      vbTable.Rows(lRowData).Range.ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
      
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
            'vbWord.Selection.InsertRowsBelow (1)
            vbTable.Rows.Add
         Else
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, lCols)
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
               
               With .Cell(lRow, 1)
                  .Width = vbTable.Cell(1, 1).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 2)
                  .Width = vbTable.Cell(1, 2).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 3)
                  .Width = vbTable.Cell(1, 3).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 4)
                  .Width = vbTable.Cell(1, 4).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 5)
                  .Width = vbTable.Cell(1, 5).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 6)
                  .Width = vbTable.Cell(1, 6).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 7)
                  .Width = vbTable.Cell(1, 7).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 8)
                  .Width = vbTable.Cell(1, 8).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 9)
                  .Width = vbTable.Cell(1, 9).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 10)
                  .Width = vbTable.Cell(1, 10).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 11)
                  .Width = vbTable.Cell(1, 11).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               End With
               
            End With
         End If
         bFirstRow = False
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Date_Mud_Check").Value) Then
            sTxt = Format(rsWell.Fields("Date_Mud_Check").Value, "dd-Mmm-yyyy")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 1).Range
         vbTable.Cell(lRow, 1).Range.Text = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Date_Time_Circ_Stopped").Value) Then
            sTxt = Format(rsWell.Fields("Date_Time_Circ_Stopped").Value, "dd-Mmm-yyyy Hh:nn")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 2).Range
         vbTable.Cell(lRow, 2).Range.Text = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Circ_Time").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Circ_Time", rsWell.Fields("Circ_Time").Value), "0.00")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 3).Range
         vbTable.Cell(lRow, 3).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mud_Name").Value) Then
            sTxt = rsWell.Fields("Mud_Name").Value
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 4).Range
         vbTable.Cell(lRow, 4).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mud_Weight").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rsWell.Fields("Mud_Weight").Value), "0.00")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 5).Range
         vbTable.Cell(lRow, 5).Range.Text = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mud_KCl_PC").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Mud_KCl_PC", rsWell.Fields("Mud_KCl_PC").Value), "0.0")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 6).Range
         vbTable.Cell(lRow, 6).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mud_Chlorides").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Mud_Chlorides", rsWell.Fields("Mud_Chlorides").Value), "0.0")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 7).Range
         vbTable.Cell(lRow, 7).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mud_Barite_PC").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Mud_Barite_PC", rsWell.Fields("Mud_Barite_PC").Value), "0.00")
         End If
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 8).Range
         vbTable.Cell(lRow, 8).Range.Text = sTxt
         
         'Rmf
         sTxt = ""
         If Not IsNull(rsWell.Fields("Rmf").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Rmf", rsWell.Fields("Rmf").Value), "0.0000")
         Else
            sTxt = "0.000"
         End If
         sTxt = sTxt & " @ "
         If Not IsNull(rsWell.Fields("Rmf_Temp").Value) Then
            sTxt = sTxt & Format(cu.getX(sUnitTbl, "Rmf_Temp", rsWell.Fields("Rmf_Temp").Value), "0.00")
         Else
            sTxt = sTxt & "0.00"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "Rmf_Temp")
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 9).Range
         vbTable.Cell(lRow, 9).Range.Text = sTxt
         
         'Rm
         sTxt = ""
         If Not IsNull(rsWell.Fields("Rm").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Rm", rsWell.Fields("Rm").Value), "0.0000")
         Else
            sTxt = "0.000"
         End If
         sTxt = sTxt & " @ "
         If Not IsNull(rsWell.Fields("Rm_Temp").Value) Then
            sTxt = sTxt & Format(cu.getX(sUnitTbl, "Rm_Temp", rsWell.Fields("Rm_Temp").Value), "0.00")
         Else
            sTxt = sTxt & "0.00"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "Rm_Temp")
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 10).Range
         vbTable.Cell(lRow, 10).Range.Text = sTxt
         
         'Rmc
         sTxt = ""
         If Not IsNull(rsWell.Fields("Rmc").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Rmc", rsWell.Fields("Rmc").Value), "0.0000")
         Else
            sTxt = "0.000"
         End If
         sTxt = sTxt & " @ "
         If Not IsNull(rsWell.Fields("Rmc_Temp").Value) Then
            sTxt = sTxt & Format(cu.getX(sUnitTbl, "Rmc_Temp", rsWell.Fields("Rmc_Temp").Value), "0.00")
         Else
            sTxt = sTxt & "0.00"
         End If
         sTxt = sTxt & " " & cu.Label(sUnitTbl, "Rmc_Temp")
         'frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRow, 11).Range
         vbTable.Cell(lRow, 11).Range.Text = sTxt
         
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
   Public Sub WL_OilBaseMud(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_OilBaseMud(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_OilBaseMud")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Weight, Mud_Fluid_Loss, Electrical_Stability, "
         sSQL = sSQL & "     Ester_Water_Ratio, WP_Salinity, WP_CaCL2, Sample_From, Date_Time_Circ_Stopped, Circ_Time "
         sSQL = sSQL & " FROM Wireline_Mud_Table "
         sSQL = sSQL & " WHERE Wireline_Mud_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " AND Mud_Type = 'O' "
         sSQL = sSQL & " ORDER BY Date_Mud_Check"
      Else
         sSQL = sSQL & " SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Weight, Mud_Fluid_Loss, Electrical_Stability, "
         sSQL = sSQL & "     Ester_Water_Ratio, WP_Salinity, WP_CaCL2, Sample_From, Date_Time_Circ_Stopped, Circ_Time "
         sSQL = sSQL & " FROM Wireline_Mud_Table "
         sSQL = sSQL & " WHERE Wireline_Mud_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " AND Mud_Type = 'O' "
         sSQL = sSQL & " ORDER BY Date_Mud_Check"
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
      
      
      frmReportGenerate.DataHeaderText "Date Mud Check", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Sample From", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Date Time Circ Stopped", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Circ Time", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Mud Type", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "MW", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Water Phase CaCl2", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "Water Phase Salinity", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "Fluid Loss", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "Electrical Stability", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "Ester Water Ratio", vbTable.Cell(lRowData, 11).Range

            With vbTable
               With .Cell(lRowData, 1)
               '.Cell(lRowData, 1).LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 2)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 3)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 4)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 5)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 6)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 7)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 8)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 9)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 10)
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 11)
                  .LeftPadding = 0
                  .RightPadding = 0
               End With
               
               .Rows(lRowData).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "Wireline_Mud_Table"
      
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Circ_Time") & ")", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_Weight") & ")", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "WP_CaCL2") & ")", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "WP_Salinity") & ")", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Mud_Fluid_Loss") & ")", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "(" & cu.Label(sUnitTbl, "Electrical_Stability") & ")", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData, 11).Range
      
      vbTable.Rows(lRowData).Range.ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
      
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
            'vbWord.Selection.InsertRowsBelow (1)
            vbTable.Rows.Add
         Else
            Set vbTable = vbSection.Range.Tables.Add(vbRange, 1, lCols)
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
               
               With .Cell(lRow, 1)
                  .Width = vbTable.Cell(1, 1).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 2)
                  .Width = vbTable.Cell(1, 2).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 3)
                  .Width = vbTable.Cell(1, 3).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 4)
                  .Width = vbTable.Cell(1, 4).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 5)
                  .Width = vbTable.Cell(1, 5).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 6)
                  .Width = vbTable.Cell(1, 6).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 7)
                  .Width = vbTable.Cell(1, 7).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 8)
                  .Width = vbTable.Cell(1, 8).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 9)
                  .Width = vbTable.Cell(1, 9).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 10)
                  .Width = vbTable.Cell(1, 10).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 11)
                  .Width = vbTable.Cell(1, 11).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               End With
               
               
            End With
         End If
         bFirstRow = False
         
         With vbTable
            sTxt = ""
            If Not IsNull(rsWell.Fields("Date_Mud_Check").Value) Then
               sTxt = Format(rsWell.Fields("Date_Mud_Check").Value, "dd-Mmm-yyyy")
            End If
            .Cell(lRow, 1).Range.Text = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Sample_From").Value) Then
               sTxt = rsWell.Fields("Sample_From").Value
            End If
            .Cell(lRow, 2).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Date_Time_Circ_Stopped").Value) Then
               sTxt = Format(rsWell.Fields("Date_Time_Circ_Stopped").Value, "dd-Mmm-yyyy Hh:nn")
            End If
            .Cell(lRow, 3).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("Circ_Time").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Circ_Time", rsWell.Fields("Circ_Time").Value), "0.00")
            End If
            .Cell(lRow, 4).Range = sTxt
   
            sTxt = ""
            If Not IsNull(rsWell.Fields("Mud_Name").Value) Then
               sTxt = rsWell.Fields("Mud_Name").Value
            End If
            .Cell(lRow, 5).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Mud_Weight").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Mud_Weight", rsWell.Fields("Mud_Weight").Value), "0.00")
            End If
            .Cell(lRow, 6).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("WP_CaCl2").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "WP_CaCl2", rsWell.Fields("WP_CaCl2").Value), "0")
            End If
            .Cell(lRow, 7).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("WP_Salinity").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "WP_Salinity", rsWell.Fields("WP_Salinity").Value), "0")
            End If
            .Cell(lRow, 8).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Mud_Fluid_Loss").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Mud_Fluid_Loss", rsWell.Fields("Mud_Fluid_Loss").Value), "0.00")
            End If
            .Cell(lRow, 9).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Electrical_Stability").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Electrical_Stability", rsWell.Fields("Electrical_Stability").Value), "0.00")
            End If
            .Cell(lRow, 10).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Ester_Water_Ratio").Value) Then
               sTxt = rsWell.Fields("Ester_Water_Ratio").Value
            End If
            .Cell(lRow, 11).Range = sTxt
         End With 'With vbTable
         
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
   Public Sub WL_Temperature(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_Temperature(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
Dim bNewRun As Boolean
Dim sCurRunID As String
Dim sCurDate As String
Dim bNewDate As Boolean
Dim bBorderHeading As Boolean
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String
Dim sCurMudID As String

   On Error GoTo err_handler
   
   bBorderHeading = False
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_Temp")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Date_Mud_Check, Mud_Type, Mud_Name, Mud_Weight, Mud_Fluid_Loss, Electrical_Stability, "
         sSQL = sSQL & "     Ester_Water_Ratio, WP_Salinity, WP_CaCL2, Sample_From, Date_Time_Circ_Stopped, Circ_Time "
         sSQL = sSQL & " FROM Wireline_Mud_Table "
         sSQL = sSQL & " WHERE Wireline_Mud_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " AND Mud_Type = 'O' "
         sSQL = sSQL & " ORDER BY Date_Mud_Check"
      Else
         sSQL = sSQL & " SELECT Wireline_Run_Table.Run_Number, Wireline_Run_Table.Run_Date, Wireline_Run_Table.Tool_String,"
         sSQL = sSQL & "     Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Run_Table.Max_BHT, Wireline_Run_Table.MaxBHTDepth,"
         sSQL = sSQL & "     Wireline_Mud_Table.Date_Mud_Check, Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time,"
         sSQL = sSQL & "     Wireline_Mud_Table.WMAuto "
         sSQL = sSQL & " FROM (Wireline_Run_Table INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto)"
         sSQL = sSQL & "     INNER JOIN Wireline_Mud_Table ON Wireline_Run_Table.WMAuto = Wireline_Mud_Table.WMAuto"
         sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " ORDER BY Date_Mud_Check,Date_Time_On_Bottom"
      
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
      
''''''''''''''''''''''''''''''''''''
''''''''''''''''''''''''''''''''''''

   bNewRun = True
   sCurRunID = ""
   sCurDate = ""
   bFirstRow = True
   
   sCurMudID = ""
   
   Do While Not rsWell.EOF
      
      If rsWell.Fields("WMAuto").Value <> sCurMudID Then
''''''''''''''''''''''''''''''''''''
         If sCurMudID <> "" Then
            
      'Border the header
      vbRange.Start = vbTable.Rows(1).Range.Start
      vbRange.End = vbTable.Rows(1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the header
      vbRange.Start = vbTable.Rows(2).Range.Start
      vbRange.End = vbTable.Rows(lRowData - 1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the data
      vbRange.Start = vbTable.Rows(lRowData).Range.Start
      vbRange.End = vbTable.Rows(lRow).Range.End
      frmReportGenerate.Border vbRange
            
             frmReportGenerate.InsertEndOfSection vbSection, vbCrLf

      ReleaseObject vbTable
      Set vbRange = vbSection.Range
      vbRange.Start = vbRange.End
            
            lRow = 0
            lRowData = 1
            bFirstRow = True
            
         End If
         
      Set oLayer = oRptObject.CLayers(1)
      lCols = oLayer.CComponents.Count 'oRptObject.CLayers(1).CComponents.Count
      
      'For Each oLayer In oRptObject.CLayers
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
      'Next
      
      frmReportGenerate.DataHeaderText "Date of Mud Check", vbTable.Cell(lRowData, 1).Range
      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_Mud_Check").Value) Then
         sTxt = Format(rsWell.Fields("Date_Mud_Check").Value, "dd-Mmm-yyyy")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range
      
      frmReportGenerate.DataHeaderText "Date / Time Circ Stopped", vbTable.Cell(lRowData, 3).Range
      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_Time_Circ_Stopped").Value) Then
         sTxt = Format(rsWell.Fields("Date_Time_Circ_Stopped").Value, "dd-Mmm-yyyy Hh:nn")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range
      
      frmReportGenerate.DataHeaderText "Circ Time" & " (" & cu.Label("Wireline_Mud_Table", "Circ_Time") & ")", vbTable.Cell(lRowData, 5).Range
      sTxt = ""
      If Not IsNull(rsWell.Fields("Circ_Time").Value) Then
         sTxt = Format(cu.getX("Wireline_Mud_Table", "Circ_Time", rsWell.Fields("Circ_Time").Value), "0.00")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 6).Range
      
      Set oLayer = oRptObject.CLayers(2)
      lCols = oLayer.CComponents.Count 'oRptObject.CLayers(1).CComponents.Count
      
      'For Each oLayer In oRptObject.CLayers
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
      
      lRowData = lRowData + 1
      frmReportGenerate.DataHeaderText "Run #", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Run Date", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Tool String", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Max BHT", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Max BHT Depth", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Date Time Logger on Bottom", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Time Since Circ. Stopped", vbTable.Cell(lRowData, 7).Range
      
            With vbTable
               With .Cell(lRow, 1)
                  '.Width = vbTable.Cell(lRowData, 1).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 2)
                  '.Width = vbTable.Cell(lRowData, 2).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 3)
                  '.Width = vbTable.Cell(lRowData, 3).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 4)
                  '.Width = vbTable.Cell(lRowData, 4).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 5)
                  '.Width = vbTable.Cell(lRowData, 5).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 6)
                  '.Width = vbTable.Cell(lRowData, 6).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 7)
                  '.Width = vbTable.Cell(lRowData, 7).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
      
            End With
      'Border the data
      'vbRange.Start = vbTable.Cell(lRowData, 1).Range.Start
      'vbRange.End = vbTable.Range.End
      'frmReportGenerate.Border vbRange
      

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "Wireline_Mud_Table"
      
      vbTable.Cell(lRowData, 1).Range.Text = ""
      vbTable.Cell(lRowData, 2).Range.Text = ""
      vbTable.Cell(lRowData, 3).Range.Text = ""
      vbTable.Cell(lRowData, 4).Range.Text = "(" & cu.Label("Wireline_Run_Table", "Max_BHT") & ")"
      vbTable.Cell(lRowData, 5).Range.Text = "(" & cu.Label("Wireline_Run_Table", "MaxBHTDepth") & ")"
      vbTable.Cell(lRowData, 6).Range.Text = ""
      vbTable.Cell(lRowData, 7).Range.Text = "(" & cu.Label("Wireline_Mud_Table", "Circ_Time") & ")"
      
      'vbTable.Rows(lRowData).Range.ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
''''''''''''''''''''''''''''''''''''
         'Header
         sCurMudID = rsWell.Fields("WMAuto").Value
      
      End If
         
         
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
               
               With .Cell(lRow, 1)
                  '.Width = vbTable.Cell(lRowData, 1).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 2)
                  '.Width = vbTable.Cell(lRowData, 2).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 3)
                  '.Width = vbTable.Cell(lRowData, 3).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 4)
                  '.Width = vbTable.Cell(lRowData, 4).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 5)
                  '.Width = vbTable.Cell(lRowData, 5).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 6)
                  '.Width = vbTable.Cell(lRowData, 6).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 7)
                  '.Width = vbTable.Cell(lRowData, 7).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
            End With
         End If
         bFirstRow = False
         
         With vbTable
            sTxt = ""
            If Not IsNull(rsWell.Fields("Run_Number").Value) Then
               sTxt = rsWell.Fields("Run_Number").Value
            End If
            .Cell(lRow, 1).Range.Text = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Run_Date").Value) Then
               sTxt = Format(rsWell.Fields("Run_Date").Value, "dd-Mmm-yyyy")
            End If
            .Cell(lRow, 2).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Tool_String").Value) Then
               sTxt = rsWell.Fields("Tool_String").Value
            End If
            .Cell(lRow, 3).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("Max_BHT").Value) Then
               sTxt = Format(cu.getX("Wireline_Run_Table", "Max_BHT", rsWell.Fields("Max_BHT").Value), "0.00")
            End If
            .Cell(lRow, 4).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("MaxBHTDepth").Value) Then
               sTxt = Format(cu.getX("Wireline_Run_Table", "MaxBHTDepth", rsWell.Fields("MaxBHTDepth").Value), "0.0")
            End If
            .Cell(lRow, 5).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Date_Time_On_Bottom").Value) Then
               sTxt = Format(rsWell.Fields("Date_Time_On_Bottom").Value, "dd-Mmm-yyyy hh:nn")
            End If
            .Cell(lRow, 6).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("Date_Time_Circ_Stopped").Value) And (Not IsNull(rsWell.Fields("Date_Time_On_Bottom").Value)) Then
               sTxt = Format(DateDiff("s", rsWell.Fields("Date_Time_Circ_Stopped").Value, rsWell.Fields("Date_Time_On_Bottom").Value) / 3600, "0.00")
            End If
            .Cell(lRow, 7).Range = sTxt
         End With 'With vbTable
         
         rsWell.MoveNext
   Loop
      
      'Border the header
      vbRange.Start = vbTable.Rows(1).Range.Start
      vbRange.End = vbTable.Rows(1).Range.End
      frmReportGenerate.Border vbRange
      
      'Border the header
      vbRange.Start = vbTable.Rows(2).Range.Start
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
   Public Sub WL_RunSummary(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WL_RunSummary(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WL_RunSummary")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Run_Number,Log_From_Depth,Log_To_Depth,Repeat_From_Depth,Repeat_to_Depth, "
         sSQL = sSQL & "   Comments,Tool_String,Date_Time_On_Bottom"
         sSQL = sSQL & " FROM Wireline_Run_Table "
         sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " ORDER BY Date_Time_On_Bottom"
      Else
         sSQL = sSQL & " SELECT Run_Number,Log_From_Depth,Log_To_Depth,Repeat_From_Depth,Repeat_to_Depth, "
         sSQL = sSQL & "   Comments,Tool_String,Date_Time_On_Bottom"
         sSQL = sSQL & " FROM Wireline_Run_Table "
         sSQL = sSQL & " WHERE Wireline_Run_Table.WHAuto = " & SqlChar(frmReportGenerate.sWHAuto)
         sSQL = sSQL & " ORDER BY Date_Time_On_Bottom"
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
      
      
      frmReportGenerate.DataHeaderText "Run #", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Tool String", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Log From Depth", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Log To Depth", vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Repeat From Depth", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Repeat To Depth", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData, 7).Range

            With vbTable
               .Rows(lRowData).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
               
               With .Cell(lRowData, 1)
               '.Cell(lRowData, 1).LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 2)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 3)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRowData, 4)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 5)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 6)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Borders(wdBorderRight).Visible = True
               End With
               With .Cell(lRowData, 7)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
               End With
               
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "Wireline_Run_Table"
      
      vbTable.Cell(lRowData, 1).Range.Text = ""
      vbTable.Cell(lRowData, 2).Range.Text = ""
      vbTable.Cell(lRowData, 3).Range.Text = "(" & cu.Label(sUnitTbl, "Log_From_Depth") & ")"
      vbTable.Cell(lRowData, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Log_To_Depth") & ")"
      vbTable.Cell(lRowData, 5).Range.Text = "(" & cu.Label(sUnitTbl, "Repeat_From_Depth") & ")"
      vbTable.Cell(lRowData, 6).Range.Text = "(" & cu.Label(sUnitTbl, "Repeat_To_Depth") & ")"
      vbTable.Cell(lRowData, 7).Range.Text = ""
      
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
               
               With .Cell(lRow, 1)
                  '.Width = vbTable.Cell(1, 1).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 2)
                  '.Width = vbTable.Cell(1, 2).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 3)
                  '.Width = vbTable.Cell(1, 3).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 4)
                  '.Width = vbTable.Cell(1, 4).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 5)
                  '.Width = vbTable.Cell(1, 5).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 6)
                  '.Width = vbTable.Cell(1, 6).Width
                  .LeftPadding = 0
                  .RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                  .Borders(wdBorderRight).Visible = True
               End With
               
               With .Cell(lRow, 7)
                  '.Width = vbTable.Cell(1, 7).Width
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                  '.Borders(-4).Visible = True
               End With
               
            End With
         End If
         bFirstRow = False
         
         With vbTable
            sTxt = ""
            If Not IsNull(rsWell.Fields("Run_Number").Value) Then
               sTxt = rsWell.Fields("Run_Number").Value
            End If
            .Cell(lRow, 1).Range.Text = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Tool_String").Value) Then
               sTxt = rsWell.Fields("Tool_String").Value
            End If
            .Cell(lRow, 2).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Log_From_Depth").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Log_From_Depth", rsWell.Fields("Log_From_Depth").Value), "0.0")
            End If
            .Cell(lRow, 3).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("Log_To_Depth").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Log_To_Depth", rsWell.Fields("Log_To_Depth").Value), "0.0")
            End If
            .Cell(lRow, 4).Range = sTxt
   
            sTxt = ""
            If Not IsNull(rsWell.Fields("Repeat_From_Depth").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Repeat_From_Depth", rsWell.Fields("Repeat_From_Depth").Value), "0.0")
            End If
            .Cell(lRow, 5).Range = sTxt
            
            sTxt = ""
            If Not IsNull(rsWell.Fields("Repeat_To_Depth").Value) Then
               sTxt = Format(cu.getX(sUnitTbl, "Repeat_To_Depth", rsWell.Fields("Repeat_To_Depth").Value), "0.0")
            End If
            .Cell(lRow, 6).Range = sTxt
      
            sTxt = ""
            If Not IsNull(rsWell.Fields("Comments").Value) Then
               sTxt = rsWell.Fields("Comments").Value
            End If
            .Cell(lRow, 7).Range = sTxt
         End With 'With vbTable
         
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
   Public Sub WLP_PressureData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLP_PressureData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
'Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
'Dim sngElapsed As Single
'Dim sngTotalElapsed As Single
'Dim sngCumTotalElapsed As Single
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLP_PressureData")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Pretest_Number,Mini_pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS, "
         sSQL = sSQL & "    Hydrostatic_before_psia,Draw_Down_Volume,IFP_psia,FSIP_psia,Gauge_Temperature,"
         sSQL = sSQL & "    Hydrostatic_After_psia,Mobility,WPD.Comments,Sample_Taken,"
         sSQL = sSQL & "    Gas_Point,Oil_Point,Water_Point,Outlier_Point,Pretest_Result "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R "
         sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT Pretest_Number,Mini_pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS, "
         sSQL = sSQL & "    Hydrostatic_before_psia,Draw_Down_Volume,IFP_psia,FSIP_psia,Gauge_Temperature,"
         sSQL = sSQL & "    Hydrostatic_After_psia,Mobility,WPD.Comments,Sample_Taken,"
         sSQL = sSQL & "    Gas_Point,Oil_Point,Water_Point,Outlier_Point,Pretest_Result "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
      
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
      
      
      frmReportGenerate.DataHeaderText "Pretest Number", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Mini Pretest Number", vbTable.Cell(lRowData, 2).Range
      frmReportGenerate.DataHeaderText "Pretest Depth MD", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Pretest Depth TVD" & g_ElevationCode, vbTable.Cell(lRowData, 4).Range
      frmReportGenerate.DataHeaderText "Hydro. Before", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Draw Down Vol", vbTable.Cell(lRowData, 6).Range
      frmReportGenerate.DataHeaderText "Initial Pressure", vbTable.Cell(lRowData, 7).Range
      frmReportGenerate.DataHeaderText "Final Pressure", vbTable.Cell(lRowData, 8).Range
      frmReportGenerate.DataHeaderText "Gauge Temp.", vbTable.Cell(lRowData, 9).Range
      frmReportGenerate.DataHeaderText "Hydro. After", vbTable.Cell(lRowData, 10).Range
      frmReportGenerate.DataHeaderText "Mobility", vbTable.Cell(lRowData, 11).Range
      frmReportGenerate.DataHeaderText "Sample Taken", vbTable.Cell(lRowData, 12).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData, 13).Range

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
               
               With .Cell(lRowData, lCols)
                  '.LeftPadding = 0
                  '.RightPadding = 0
                  .Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
               End With
               
            End With

      vbTable.Rows.Add
      lRow = lRow + 1
      lRowData = lRowData + 1
      
      sUnitTbl = "Wireline_Pressure_Data_Table"
      
      vbTable.Cell(lRowData, 1).Range.Text = ""
      vbTable.Cell(lRowData, 2).Range.Text = ""
      vbTable.Cell(lRowData, 3).Range.Text = "(" & cu.Label(sUnitTbl, "Pretest_Depth_MD") & ")"
      vbTable.Cell(lRowData, 4).Range.Text = "(" & cu.Label(sUnitTbl, "Pretest_Depth_TVDSS") & ")"
      vbTable.Cell(lRowData, 5).Range.Text = "(" & cu.Label(sUnitTbl, "Hydrostatic_before_psia") & ")"
      vbTable.Cell(lRowData, 6).Range.Text = "(" & cu.Label(sUnitTbl, "Draw_Down_Volume") & ")"
      vbTable.Cell(lRowData, 7).Range.Text = "(" & cu.Label(sUnitTbl, "IFP_psia") & ")"
      vbTable.Cell(lRowData, 8).Range.Text = "(" & cu.Label(sUnitTbl, "FSIP_psia") & ")"
      vbTable.Cell(lRowData, 9).Range.Text = "(" & cu.Label(sUnitTbl, "Gauge_Temperature") & ")"
      vbTable.Cell(lRowData, 10).Range.Text = "(" & cu.Label(sUnitTbl, "Hydrostatic_After_psia") & ")"
      vbTable.Cell(lRowData, 11).Range.Text = "(" & cu.Label(sUnitTbl, "Mobility") & ")"
      vbTable.Cell(lRowData, 12).Range.Text = ""
      vbTable.Cell(lRowData, 13).Range.Text = ""
      
      'vbTable.Rows(lRowData).Range.ParagraphFormat.Alignment = 1 'wdAlignParagraphCenter
      
   bNewRun = True
   sCurRunID = ""
   sCurDate = ""
   bFirstRow = True
   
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
               
               With .Cell(lRow, lCols)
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
         If Not IsNull(rsWell.Fields("Pretest_Number").Value) Then
            sTxt = rsWell.Fields("Pretest_Number").Value
         End If
         vbTable.Cell(lRow, 1).Range.Text = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mini_pretest_Number").Value) Then
            sTxt = rsWell.Fields("Mini_pretest_Number").Value
         End If
         vbTable.Cell(lRow, 2).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Pretest_Depth_MD").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Pretest_Depth_MD", rsWell.Fields("Pretest_Depth_MD").Value), "0.0")
         End If
         vbTable.Cell(lRow, 3).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("Pretest_Depth_TVDSS").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Pretest_Depth_TVDSS", rsWell.Fields("Pretest_Depth_TVDSS").Value), "0.0")
         End If
         vbTable.Cell(lRow, 4).Range = sTxt

         sTxt = ""
         If Not IsNull(rsWell.Fields("Hydrostatic_before_psia").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Hydrostatic_before_psia", rsWell.Fields("Hydrostatic_before_psia").Value), "0.0")
            'sTxt = Format((rsWell.Fields("Hydrostatic_before_psia").Value), "0.0")
         End If
         vbTable.Cell(lRow, 5).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Draw_Down_Volume").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Draw_Down_Volume", rsWell.Fields("Draw_Down_Volume").Value), "0.00")
            'sTxt = Format((rsWell.Fields("Draw_Down_Volume").Value), "0.00")
         End If
         vbTable.Cell(lRow, 6).Range = sTxt
   
         sTxt = ""
         If Not IsNull(rsWell.Fields("IFP_psia").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "IFP_psia", rsWell.Fields("IFP_psia").Value), "0.0")
            'sTxt = Format((rsWell.Fields("IFP_psia").Value), "0.0")
         End If
         vbTable.Cell(lRow, 7).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("FSIP_psia").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "FSIP_psia", rsWell.Fields("FSIP_psia").Value), "0.0")
            'sTxt = Format((rsWell.Fields("FSIP_psia").Value), "0.0")
         End If
         vbTable.Cell(lRow, 8).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Gauge_Temperature").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Gauge_Temperature", rsWell.Fields("Gauge_Temperature").Value), "0.0")
            'sTxt = Format((rsWell.Fields("Gauge_Temperature").Value), "0.0")
         End If
         vbTable.Cell(lRow, 9).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Hydrostatic_After_psia").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Hydrostatic_After_psia", rsWell.Fields("Hydrostatic_After_psia").Value), "0.0")
            'sTxt = Format((rsWell.Fields("Hydrostatic_After_psia").Value), "0.0")
         End If
         vbTable.Cell(lRow, 10).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Mobility").Value) Then
            sTxt = Format(cu.getX(sUnitTbl, "Mobility", rsWell.Fields("Mobility").Value), "0.0")
            'sTxt = Format((rsWell.Fields("Mobility").Value), "0.0")
         End If
         vbTable.Cell(lRow, 11).Range = sTxt
         
         sTxt = "No"
         If Not IsNull(rsWell.Fields("Sample_Taken").Value) Then
            If rsWell.Fields("Sample_Taken").Value <> 0 Then
               sTxt = "Yes"
            End If
         End If
         vbTable.Cell(lRow, 12).Range = sTxt
         
         sTxt = ""
         If Not IsNull(rsWell.Fields("Comments").Value) Then
            sTxt = rsWell.Fields("Comments").Value
         End If
         vbTable.Cell(lRow, 13).Range = sTxt
         
         rsWell.MoveNext
         
         DoEvents
   Loop
      
   'Border the header
   vbRange.Start = vbTable.Rows(1).Range.Start
   vbRange.End = vbTable.Rows(lRowData - 1).Range.End
   frmReportGenerate.Border vbRange
   
   vbTable.Rows(lRowData - 2).HeadingFormat = True
   vbTable.Rows(lRowData - 1).HeadingFormat = True
   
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
   Public Sub WLP_ToolData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLP_ToolData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
'Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
'Dim sngElapsed As Single
'Dim sngTotalElapsed As Single
'Dim sngCumTotalElapsed As Single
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLP_ToolData")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Tool_Type,Probe_Type,Probe_Diameter,Quartz_Gauge_Type,Tool_Configuration "
         sSQL = sSQL & " FROM Wireline_Pressure_Header_Table WPH" ',Wireline_Run_Table R "
         sSQL = sSQL & " WHERE WPH.WRAuto = " & SqlChar(frmReportGenerate.sWLPAuto) 'R.WRAuto"
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT Tool_Type,Probe_Type,Probe_Diameter,Quartz_Gauge_Type,Tool_Configuration "
         sSQL = sSQL & " FROM Wireline_Pressure_Header_Table WPH"
         sSQL = sSQL & " WHERE WPH.WRAuto = " & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto"
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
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
      
      
      frmReportGenerate.DataHeaderText "Tool Type", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Probe Type", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Probe Diameter", vbTable.Cell(lRowData + 2, 1).Range

      frmReportGenerate.DataHeaderText "Quartz Gauge Type", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "Tool Configuration", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "", vbTable.Cell(lRowData + 2, 3).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("Tool_Type").Value) Then
         sTxt = rsWell.Fields("Tool_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Probe_Type").Value) Then
         sTxt = rsWell.Fields("Probe_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Probe_Diameter").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Header_Table", "Probe_Diameter", rsWell.Fields("Probe_Diameter").Value), "0.0") & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Quartz_Gauge_Type").Value) Then
         sTxt = rsWell.Fields("Quartz_Gauge_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Tool_Configuration").Value) Then
         sTxt = rsWell.Fields("Tool_Configuration").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      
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
   Public Sub WLP_RunData(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLP_RunData(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
'Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
'Dim sngElapsed As Single
'Dim sngTotalElapsed As Single
'Dim sngCumTotalElapsed As Single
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLP_RunData")
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
'      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
'         sSQL = sSQL & " SELECT Run_Number,Tool_String,Run_Date,Date_Time_On_Bottom "
'         sSQL = sSQL & " FROM Wireline_Run_Table "
'         sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmReportGenerate.sWLPAuto)
'      Else
         sSQL = sSQL & " SELECT Run_Number,Tool_String,Run_Date,Date_Time_On_Bottom "
         sSQL = sSQL & " FROM Wireline_Run_Table "
         sSQL = sSQL & " WHERE WRAuto = " & SqlChar(frmReportGenerate.sWLPAuto)
'      End If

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
      
      
      frmReportGenerate.DataHeaderText "Run No", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Tool String", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Run Date", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Date Time Lgr On Bottom", vbTable.Cell(lRowData + 3, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("Run_Number").Value) Then
         sTxt = rsWell.Fields("Run_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Tool_String").Value) Then
         sTxt = rsWell.Fields("Tool_String").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Run_Date").Value) Then
         sTxt = Format(rsWell.Fields("Run_Date").Value, "dd-Mmm-yyyy Hh:nn:ss")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Date_Time_On_Bottom").Value) Then
         sTxt = Format(rsWell.Fields("Date_Time_On_Bottom").Value, "dd-Mmm-yyyy Hh:nn:ss")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      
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
   Public Sub WLSPL_Header(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_Header(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
'Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
'Dim sngElapsed As Single
'Dim sngTotalElapsed As Single
'Dim sngCumTotalElapsed As Single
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
   
   'Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_Header")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS,SampleNumber "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT Pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS,SampleNumber "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
      End If

      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close


      Set vbSection = vbDoc.Sections(vbDoc.Sections.Count)
      With vbSection.PageSetup
      '   sngSectionWidth = (.PageWidth - .LeftMargin - .RightMargin) * (oRptObject.WidthPct / 100)
      End With
      
      'If oRptObject.ShowHeading Then
      '   frmReportGenerate.CreateHeading oRptObject.HeadingCaption, iLevel, sngSectionWidth
      'End If
      
      sTxt = "SAMPLE #: "
      If Not IsNull(rsWell.Fields("SampleNumber").Value) Then
         sTxt = sTxt & rsWell.Fields("SampleNumber").Value & " "
      End If
      
      sTxt = sTxt & " At "
      
      If Not IsNull(rsWell.Fields("Pretest_Depth_MD").Value) Then
         sTxt = sTxt & Format(cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_MD", rsWell.Fields("Pretest_Depth_MD").Value), "#,000.0") & " "
      End If
      
      sTxt = sTxt & "(" & cu.Label("Wireline_Pressure_Data_Table", "Pretest_Depth_MD") & ") MDRT"
      
      frmReportGenerate.CreateHeading sTxt, iLevel, -1 'sngSectionWidth
      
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
   Public Sub WLSPL_PreTest(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_PreTest(vbDoc As Object, Optional ByVal iLevel As Long = 1)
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
'Dim sRigRTAboveDatum As Single
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
'Dim sngElapsed As Single
'Dim sngTotalElapsed As Single
'Dim sngCumTotalElapsed As Single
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_PreTest")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS, "
         sSQL = sSQL & "    FSIP_psia,Gauge_Temperature,Mobility "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT Pretest_Number,Pretest_Depth_MD,Pretest_Depth_TVDSS, "
         sSQL = sSQL & "    FSIP_psia,Gauge_Temperature,Mobility "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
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
      
      
      frmReportGenerate.DataHeaderText "Pretest No", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Depth MD", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Depth TVD" & g_ElevationCode, vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "FSIP", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Gauge Temp", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Mobility", vbTable.Cell(lRowData + 5, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("Pretest_Number").Value) Then
         sTxt = rsWell.Fields("Pretest_Number").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Pretest_Depth_MD").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_MD", rsWell.Fields("Pretest_Depth_MD").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Pretest_Depth_TVDSS").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", rsWell.Fields("Pretest_Depth_TVDSS").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("FSIP_psia").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", rsWell.Fields("FSIP_psia").Value), "0.0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Gauge_Temperature").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Gauge_Temperature", rsWell.Fields("Gauge_Temperature").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Mobility").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Mobility", rsWell.Fields("Mobility").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
      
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
   Public Sub WLSPL_Sampling(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_Sampling(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_Sampling")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT Volume_Pumped,OFA_Colour,OFA_Fluid_Type,Resistivity_Initial,Resistivity_End, "
         sSQL = sSQL & "    Start_Pumpout_Time,End_Pumpout_Time,Open_To_Chamber_Time,Seal_Chamber_Time "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " AND WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT Volume_Pumped,OFA_Colour,OFA_Fluid_Type,Resistivity_Initial,Resistivity_End, "
         sSQL = sSQL & "    Start_Pumpout_Time,End_Pumpout_Time,Open_To_Chamber_Time,Seal_Chamber_Time "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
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
      
      
      frmReportGenerate.DataHeaderText "Vol. Pumped", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "OFA Color", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "OFA Fluid Type", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Resistivity Initial", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Resistivity Final", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Pump Time", vbTable.Cell(lRowData + 5, 1).Range
      frmReportGenerate.DataHeaderText "Sampling Time", vbTable.Cell(lRowData + 6, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("Volume_Pumped").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Volume_Pumped", rsWell.Fields("Volume_Pumped").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("OFA_Colour").Value) Then
         sTxt = rsWell.Fields("OFA_Colour").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("OFA_Fluid_Type").Value) Then
         sTxt = rsWell.Fields("OFA_Fluid_Type").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Resistivity_Initial").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Resistivity_Initial", rsWell.Fields("Resistivity_Initial").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Resistivity_End").Value) Then
         sTxt = Format(cu.getX("Wireline_Pressure_Data_Table", "Resistivity_End", rsWell.Fields("Resistivity_End").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Start_Pumpout_Time").Value) And Not IsNull(rsWell.Fields("End_Pumpout_Time").Value) Then
         sTxt = Format(DateDiff("s", rsWell.Fields("Start_Pumpout_Time").Value, rsWell.Fields("End_Pumpout_Time").Value) / 60, "0.00")
         sTxt = sTxt & " Mins"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("Open_To_Chamber_Time").Value) And Not IsNull(rsWell.Fields("Seal_Chamber_Time").Value) Then
         sTxt = Format(DateDiff("s", rsWell.Fields("Open_To_Chamber_Time").Value, rsWell.Fields("Seal_Chamber_Time").Value) / 60, "0.00")
         sTxt = sTxt & " Mins"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 2).Range
      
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
   Public Sub WLSPL_Chamber(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_Chamber(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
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
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_Chamber")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " AND WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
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
      
      
      frmReportGenerate.DataHeaderText "Sample Date", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Chamber Size", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Chamber No", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Chamber Press", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData + 4, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("SampleDate").Value) Then
         sTxt = Format(rsWell.Fields("SampleDate").Value, "dd-Mmm-yyyy Hh:nn:ss")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("ChamberSize").Value) Then
         sTxt = Format(cu.getX("Wireline_Sample_Table", "ChamberSize", rsWell.Fields("ChamberSize").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("ChamberNumber").Value) Then
         sTxt = rsWell.Fields("ChamberNumber").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("ChamberPressurepsig").Value) Then
         sTxt = Format(cu.getX("Wireline_Sample_Table", "ChamberPressurepsig", rsWell.Fields("ChamberPressurepsig").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Comments").Value) Then
         sTxt = rsWell.Fields("Comments").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 1).Range
      
exit_sub:
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub WLSPL_GasSample(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_GasSample(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
Dim bNewRun As Boolean
Dim sCurRunID As String
Dim sCurDate As String
Dim bNewDate As Boolean
Dim bBorderHeading As Boolean
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String
Dim bFirstOne As Boolean

   On Error GoTo err_handler
   
   bBorderHeading = False
   bFirstOne = True
   sUnitTbl = "tblWLGSamples"
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_GasSample")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         'sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         'sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         'sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
         
         sSQL = sSQL & " SELECT GS.SampleNo,GS.vol,GS.density,GS.c1,GS.c2,GS.c3,GS.ic4,GS.nc4,GS.ic5,"
         sSQL = sSQL & "    GS.nc5,GS.c6plus,GS.co2,GS.h2s,GS.comments,WST.WSAuto,tblWLSTCodes.STDesc"
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         sSQL = sSQL & "    INNER JOIN tblWLGSamples GS ON GS.WSAuto = WST.WSAuto "
         sSQL = sSQL & "    INNER JOIN tblWLSTCodes ON tblWLSTCodes.STAuto = GS.Sample_type "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY GS.SampleNo ASC"
      End If

      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close

'If rsWell.State <> adStateOpen Then
'   GoTo exit_sub
'End If
'If rsWell.EOF Then
'   GoTo exit_sub
'End If
 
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
      
   Do While Not rsWell.EOF
   
      If Not bFirstOne Then
         frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
      Else
         bFirstOne = False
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
      
      
      frmReportGenerate.DataHeaderText "Sample No", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Sample Type", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Volume", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Density", vbTable.Cell(lRowData + 3, 1).Range
      
      frmReportGenerate.DataHeaderText "C1", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "C2", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "C3", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "iC4", vbTable.Cell(lRowData + 3, 3).Range
      frmReportGenerate.DataHeaderText "nC4", vbTable.Cell(lRowData + 4, 3).Range
      
      frmReportGenerate.DataHeaderText "iC5", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "nC5", vbTable.Cell(lRowData + 1, 5).Range
      frmReportGenerate.DataHeaderText "C6+", vbTable.Cell(lRowData + 2, 5).Range
      frmReportGenerate.DataHeaderText "CO2", vbTable.Cell(lRowData + 3, 5).Range
      frmReportGenerate.DataHeaderText "H2S", vbTable.Cell(lRowData + 4, 5).Range
      
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData + 5, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("SampleNo").Value) Then
         sTxt = rsWell.Fields("SampleNo").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("STDesc").Value) Then
         sTxt = rsWell.Fields("STDesc").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("vol").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "vol", rsWell.Fields("vol").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("density").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "density", rsWell.Fields("density").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("c1").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "c1", rsWell.Fields("c1").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("c2").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "c2", rsWell.Fields("c2").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("c3").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "c3", rsWell.Fields("c3").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("ic4").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ic4", rsWell.Fields("ic4").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("nc4").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "nc4", rsWell.Fields("nc4").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 4).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("ic5").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "ic5", rsWell.Fields("ic5").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("nc5").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "nc5", rsWell.Fields("nc5").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("c6plus").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "c6plus", rsWell.Fields("c6plus").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("co2").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "co2", rsWell.Fields("co2").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("h2s").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "h2s", rsWell.Fields("h2s").Value), "0")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 6).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("comments").Value) Then
         sTxt = rsWell.Fields("comments").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
      
      rsWell.MoveNext
   Loop
   
exit_sub:
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


#If EarlyBind Then
   Public Sub WLSPL_FluidSample(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_FluidSample(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
Dim bNewRun As Boolean
Dim sCurRunID As String
Dim sCurDate As String
Dim bNewDate As Boolean
Dim bBorderHeading As Boolean
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String
Dim bFirstOne As Boolean

   On Error GoTo err_handler
   
   bBorderHeading = False
   bFirstOne = True
   sUnitTbl = "tblWLWSamples"
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_FluidSample")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         'sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         'sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         'sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
         
         sSQL = sSQL & " SELECT WS.SampleNo,WS.vol,WS.density,WS.colour,WS.fluor,WS.NO3,WS.pH,WS.Cl, "
         sSQL = sSQL & "    WS.K,WS.tracer,WS.Rw,WS.RwTemp,WS.comments,WST.WSAuto,tblWLSTCodes.STDesc "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         sSQL = sSQL & "    INNER JOIN tblWLWSamples WS ON WS.WSAuto = WST.WSAuto "
         sSQL = sSQL & "    INNER JOIN tblWLSTCodes ON tblWLSTCodes.STAuto = WS.Sample_type "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY WS.SampleNo ASC"
      End If

      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close

'If rsWell.State <> adStateOpen Then
'   GoTo exit_sub
'End If
'If rsWell.EOF Then
'   GoTo exit_sub
'End If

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
      
   Do While Not rsWell.EOF
      
      If Not bFirstOne Then
         frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
      Else
         bFirstOne = False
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
      
      
      frmReportGenerate.DataHeaderText "Sample No", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Sample Type", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Volume", vbTable.Cell(lRowData + 2, 1).Range
      frmReportGenerate.DataHeaderText "Density", vbTable.Cell(lRowData + 3, 1).Range
      
      frmReportGenerate.DataHeaderText "Chlorides", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "K+", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "pH", vbTable.Cell(lRowData + 2, 3).Range
      frmReportGenerate.DataHeaderText "NO3", vbTable.Cell(lRowData + 3, 3).Range
      
      frmReportGenerate.DataHeaderText "Tracer", vbTable.Cell(lRowData, 5).Range
      frmReportGenerate.DataHeaderText "Rw", vbTable.Cell(lRowData + 1, 5).Range
      frmReportGenerate.DataHeaderText "RW Temp", vbTable.Cell(lRowData + 2, 5).Range
      
      frmReportGenerate.DataHeaderText "Color", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Fluor.", vbTable.Cell(lRowData + 5, 1).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData + 6, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("SampleNo").Value) Then
         sTxt = rsWell.Fields("SampleNo").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("STDesc").Value) Then
         sTxt = rsWell.Fields("STDesc").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("vol").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "vol", rsWell.Fields("vol").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("density").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "density", rsWell.Fields("density").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("Cl").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Cl", rsWell.Fields("Cl").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("K").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "K", rsWell.Fields("K").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("pH").Value) Then
         sTxt = Format(rsWell.Fields("pH").Value, "0.00")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("NO3").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "NO3", rsWell.Fields("NO3").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 4).Range

      
      sTxt = ""
      If Not IsNull(rsWell.Fields("tracer").Value) Then
         sTxt = rsWell.Fields("tracer").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("Rw").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "Rw", rsWell.Fields("Rw").Value), "0.000")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 6).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("RwTemp").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "RwTemp", rsWell.Fields("RwTemp").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 6).Range

      sTxt = ""
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 5).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("colour").Value) Then
         sTxt = rsWell.Fields("colour").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("fluor").Value) Then
         sTxt = rsWell.Fields("fluor").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("comments").Value) Then
         sTxt = rsWell.Fields("comments").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 6, 2).Range
   
      rsWell.MoveNext
   Loop
      
exit_sub:
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub



#If EarlyBind Then
   Public Sub WLSPL_HCSample(vbDoc As Word.Document, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Word.Section
   Dim vbRange As Word.Range
   Dim vbTable As Word.Table
#Else
   Public Sub WLSPL_HCSample(vbDoc As Object, Optional ByVal iLevel As Long = 1)
   Dim vbSection As Object
   Dim vbRange As Object
   Dim vbTable As Object
#End If
Dim sSQL As String
Dim rsWell As ADODB.Recordset
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim oRptObject As PDSIReport.CReportObject
Dim sngSectionWidth As Single
Dim sngRowWidth As Single
Dim oLayer As PDSIReport.CLayer
Dim oComp As PDSIReport.CComponent
Dim lRow As Long
Dim lCol As Long
Dim lRowData As Long
Dim lLayer As Long
Dim bNewRun As Boolean
Dim sCurRunID As String
Dim sCurDate As String
Dim bNewDate As Boolean
Dim bBorderHeading As Boolean
Dim bFirstRow As Boolean
Dim lvar As Long
Dim lCols As Long
Dim sUnitTbl As String
Dim bFirstOne As Boolean

   On Error GoTo err_handler
   
   bBorderHeading = False
   bFirstOne = True
   sUnitTbl = "tblWLHCSamples"
   
   If iLevel < 1 Then iLevel = 1
   If iLevel > MAX_NODE_LEVEL Then iLevel = MAX_NODE_LEVEL
   
   Set oRptObject = frmReportGenerate.stdFuncs.CReportObjects("WLSPL_HCSample")

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString 'g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr

   'RWEB_Open
         
'   sRigRTAboveDatum = 0
      
      sSQL = ""
      
      If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD,Wireline_Run_Table R, Wireline_Sample_Table WST "
         'sSQL = sSQL & " WHERE WPD.WRAuto = R.WRAuto"
         'sSQL = sSQL & " AND WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " AND R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY ST.Pretest_Number"
      Else
         'sSQL = sSQL & " SELECT SampleDate,ChamberSize,ChamberNumber,ChamberPressurepsig,WST.Comments "
         'sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         'sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sWLPAuto)
         'sSQL = sSQL & " ORDER BY WPD.Pretest_Number"
         
         sSQL = sSQL & " SELECT HCS.SampleNo,HCS.volume,HCS.pp,HCS.api,HCS.gor,HCS.colour,HCS.fluor, "
         sSQL = sSQL & "    HCS.comments,WST.WSAuto,tblWLSTCodes.STDesc "
         sSQL = sSQL & " FROM Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table R ON WPD.WRAuto = R.WRAuto "
         sSQL = sSQL & "    INNER JOIN Wireline_Sample_Table WST ON WST.WPDAuto = WPD.WPDAuto "
         sSQL = sSQL & "    INNER JOIN tblWLHCSamples HCS ON HCS.WSAuto = WST.WSAuto "
         sSQL = sSQL & "    INNER JOIN tblWLSTCodes ON tblWLSTCodes.STAuto = HCS.Sample_type "
         'sSQL = sSQL & " WHERE R.WRAuto=" & SqlChar(frmReportGenerate.sSampAuto)
         sSQL = sSQL & " WHERE WST.WSAuto=" & SqlChar(frmReportGenerate.sWSAuto)
         sSQL = sSQL & " ORDER BY HCS.SampleNo ASC"
      End If

      RWEB_Open
      Set rsWell = New ADODB.Recordset
      rsWell.CursorLocation = adUseClient
      rsWell.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsWell.ActiveConnection = Nothing
      RWEB_Close

'If rsWell.State <> adStateOpen Then
'   GoTo exit_sub
'End If
'If rsWell.EOF Then
'   GoTo exit_sub
'End If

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
      
   Do While Not rsWell.EOF
   
      If Not bFirstOne Then
         frmReportGenerate.InsertEndOfSection vbSection, vbCrLf
      Else
         bFirstOne = False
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
      
      
      frmReportGenerate.DataHeaderText "Sample No", vbTable.Cell(lRowData, 1).Range
      frmReportGenerate.DataHeaderText "Sample Type", vbTable.Cell(lRowData + 1, 1).Range
      frmReportGenerate.DataHeaderText "Volume", vbTable.Cell(lRowData + 2, 1).Range
      
      frmReportGenerate.DataHeaderText "Pour", vbTable.Cell(lRowData, 3).Range
      frmReportGenerate.DataHeaderText "API Gravity", vbTable.Cell(lRowData + 1, 3).Range
      frmReportGenerate.DataHeaderText "pH", vbTable.Cell(lRowData + 2, 3).Range
      
      frmReportGenerate.DataHeaderText "Color", vbTable.Cell(lRowData + 3, 1).Range
      frmReportGenerate.DataHeaderText "Fluor.", vbTable.Cell(lRowData + 4, 1).Range
      frmReportGenerate.DataHeaderText "Comments", vbTable.Cell(lRowData + 5, 1).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("SampleNo").Value) Then
         sTxt = rsWell.Fields("SampleNo").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("STDesc").Value) Then
         sTxt = rsWell.Fields("STDesc").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 2).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("volume").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "volume", rsWell.Fields("volume").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 2).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("pp").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "pp", rsWell.Fields("pp").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("api").Value) Then
         sTxt = Format(cu.getX(sUnitTbl, "api", rsWell.Fields("api").Value), "0.00")
         sTxt = sTxt & " (" & cu.Label & ")"
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 1, 4).Range

      sTxt = ""
      If Not IsNull(rsWell.Fields("gor").Value) Then
         sTxt = Format(rsWell.Fields("gor").Value, "0.00")
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 2, 4).Range


      sTxt = ""
      If Not IsNull(rsWell.Fields("colour").Value) Then
         sTxt = rsWell.Fields("colour").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 3, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("fluor").Value) Then
         sTxt = rsWell.Fields("fluor").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 4, 2).Range
      
      sTxt = ""
      If Not IsNull(rsWell.Fields("comments").Value) Then
         sTxt = rsWell.Fields("comments").Value
      End If
      frmReportGenerate.DataValueText sTxt, vbTable.Cell(lRowData + 5, 2).Range
   
      rsWell.MoveNext
   Loop
   
exit_sub:
   ReleaseObject vbTable
   ReleaseObject vbRange
   ReleaseObject vbSection
   ReleaseObject oRptObject
   ReleaseObject cu
   Exit Sub
   
err_handler:
   MsgBox Err.number & ":" & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub

