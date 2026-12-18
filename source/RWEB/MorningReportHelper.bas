Attribute VB_Name = "MorningReportHelper"
Option Explicit


Private Const ERROR_BASE As Long = 100
Private Const ERROR_SOURCE As String = "MorningReportHelper"


'

Public Function GetFormationTops(ByRef HoleData As ADODB.Recordset) As ADODB.Recordset
   
    'define SQL
    Dim strSQL As String
    strSQL = "SELECT [Formation_Name], [Depth_Prognosis_MD], [Depth_Prognosis_TVD], [Actual_Prognosis_MD], " + _
        "[Actual_Prognosis_TVD], [Picks_Based_On] " + _
        "FROM [Well_Formation_Tops_Table] Inner Join LU_Formations " + _
        "On Well_Formation_Tops_Table.[FormationID] = LU_Formations.[FormationID]"
    
    Dim strFilter As String
    strFilter = CreateFormationTopsFilter(HoleData)
    If strFilter <> "" Then
        strSQL = strSQL + " WHERE " + CreateFormationTopsFilter(HoleData)
    End If
    strSQL = strSQL + " ORDER BY Seq"
    
    'get data and return
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordset(strSQL)
    Set GetFormationTops = adr
    
End Function

Private Function CreateFormationTopsFilter(ByRef HoleData As ADODB.Recordset) As String

    'create business objects
    Dim cu As PDSIUOM.UOM
    Set cu = New PDSIUOM.UOM
    cu.Load
    
    'get parent holes
    Dim ParentHoles As Variant
    ParentHoles = GetParentHoles(Current.Well.HoleID)
    
    Dim intUserSet As Integer
    intUserSet = Cur_UserSet
    
    Dim sSql As String
    sSql = "Well_Formation_Tops_Table.HoleId = " & SqlGUID(HoleData("HoleID")) + " " + _
        " AND Well_Formation_Tops_Table.UserSetID = " & CStr(intUserSet)

    ' build parent hole filter to make top-hole data visible (& read only!)
    Dim sParentFilter As String, i As Integer
    sParentFilter = ""
    If UBound(ParentHoles, 2) > 0 Then
        For i = 1 To UBound(ParentHoles, 2)
          If Not IsNull(ParentHoles(2, i)) Then
            sParentFilter = sParentFilter _
              & " OR (Well_Formation_Tops_Table.HoleID = " & SqlGUID(ParentHoles(1, i)) _
              & " AND Well_Formation_Tops_Table.Actual_Prognosis_MD <= " _
              & cu.storeY("tblSidetrack", "KO_Depth", IIf(IsNull(ParentHoles(2, i)), 0, ParentHoles(2, i))) _
              & " AND Well_Formation_Tops_Table.UserSetID = " & CStr(intUserSet) & ")"
          End If
        Next
    End If
    
    sSql = sSql + sParentFilter
    CreateFormationTopsFilter = sSql
    
End Function

Public Function GetSurvey(ByRef HoleData As ADODB.Recordset, _
    Optional ByVal Definitive As Boolean = True, _
    Optional ByVal FromDepth As Variant, _
    Optional ByVal ToDepth As Variant _
    ) As ADODB.Recordset
    
    'Construct SQL
    Dim strSQL As String
    strSQL = "Select Survey_Depth, Inclination, Azimuth, TVDRT, TVDSS, " + _
        "Vert_Section, DLS, Local_X, Local_Y  " + _
        "From Dir_Survey_Hdr Inner Join Dir_Survey_Station " + _
        "On Dir_Survey_Hdr.Dir_Survey_ID = Dir_Survey_Station.Dir_Survey_ID " + _
        "Where Well_ID = " + SqlGUID(HoleData("WellID")) + " " + _
        "And Hole_ID = " + SqlGUID(HoleData("HoleID")) + " " + _
        "And Definitive_Survey = 1 "
    If Not (IsMissing(FromDepth) Or IsMissing(ToDepth)) Then
        strSQL = strSQL + "And Survey_Depth >= " + CStr(FromDepth) + " And Survey_Depth <= " + CStr(ToDepth) + " "
    End If
    strSQL = strSQL + "Order By Survey_Depth"
    
    'Get data and return
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordset(strSQL)
    Set GetSurvey = adr
    
End Function

Public Function GetHoleID(ByVal WellName As String) As String

    Dim strSQL As String
    strSQL = "SELECT  dbo.tblSideTrack.HoleID " + _
        "FROM dbo.Well_Table INNER JOIN  dbo.tblSideTrack ON dbo.Well_Table.Seq = dbo.tblSideTrack.WellID " + _
        "WHERE Well = '" + Replace(WellName, "'", "''") + "'"

    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.open strSQL, cnRweb, adOpenStatic, adLockReadOnly

    If Not (adr.BOF And adr.EOF) Then
        GetHoleID = Trim$(adr(0) & "") 'avoid error coz of null value
    Else
        Err.Raise vbObjectError + ERROR_BASE + 10, ERROR_SOURCE, "Hole data cannot be found."
    End If

    adr.Close
    Set adr = Nothing

End Function

Public Function GetWell(ByVal WellID As String) As ADODB.Recordset
    
    Dim strSQL As String
    strSQL = "Select * From Well_Table Where Seq = '" + WellID + "'"
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordset(strSQL)
    If adr.BOF And adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 20, ERROR_SOURCE, "Well data cannot be found."
    End If
    Set GetWell = adr
    
End Function

Public Function GetHole(ByVal HoleID As String) As ADODB.Recordset
    
    Dim strSQL As String
    strSQL = "Select * From tblSideTrack Where HoleID = '" + HoleID + "'"
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordset(strSQL)
    If adr.BOF And adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 30, ERROR_SOURCE, "Hole data cannot be found."
    End If
    Set GetHole = adr
    
End Function

Public Function GetParentHoles(ByVal HoleID As String) As Variant
    
    
    Dim iHoles As Long, i As Long
    Dim sSql As String
    Dim rs_RelatedHoles As ADODB.Recordset
    Dim cu As PDSIUOM.UOM
    Dim fld As ADODB.Field
    
    On Error GoTo err_handler
   'i = 3 / 0
'Trace "Set cu = New PDSIUOM.UOM", "Main.UpdateParentHoles"
    Set cu = New PDSIUOM.UOM
'Trace "cu.ConnectionString=" & cnRweb.ConnectionString, "Main.UpdateParentHoles"
    cu.connectionString = cnRweb.connectionString
'Trace "cu.Load", "Main.UpdateParentHoles"

    Dim ParentHoles() As Variant
    
    'cu.Load cu.ConnectionString, Cur_DisplayUnit 'remarked by DI, replaced by the following line
    cu.Load cnRweb.connectionString, Cur_DisplayUnit ' Settings.GetSelectedUnitSystem

    'build array to be used for creating parent hole filter
    iHoles = 0
    ReDim ParentHoles(1 To 5, iHoles)
    sSql = "SELECT HoleID, ParentHoleID, ko_depth, td_drillermd, WellType,Sidetrack From tblSideTrack"
    Set rs_RelatedHoles = GetDisconnectedRecordset(sSql)
    
    If rs_RelatedHoles.RecordCount > 0 Then
        rs_RelatedHoles.MoveFirst
        If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            rs_RelatedHoles.Find "HoleId =" & SqlGUID(HoleID)
        Else
            rs_RelatedHoles.Find "HoleId =" & SqlChar(HoleID)
        End If
        
        Do While True
            If rs_RelatedHoles.EOF Then Exit Do
            
            If Not IsNull(rs_RelatedHoles!ParentHoleID) Then
                iHoles = iHoles + 1
                ReDim Preserve ParentHoles(1 To 5, iHoles)
                ParentHoles(1, iHoles) = rs_RelatedHoles!ParentHoleID & ""
                Set fld = rs_RelatedHoles.fields("KO_Depth")
                ParentHoles(2, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(3, iHoles) = rs_RelatedHoles!HoleID
                Set fld = rs_RelatedHoles.fields("td_drillermd")
                ParentHoles(4, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(5, iHoles) = rs_RelatedHoles!WellType
            '   Debug.Print iHoles; ParentHoles(1, iHoles); ParentHoles(2, iHoles); _
                  ParentHoles(3, iHoles); ParentHoles(5, iHoles)
                rs_RelatedHoles.MoveFirst
                rs_RelatedHoles.Find "HoleID = " & SqlChar(ParentHoles(1, iHoles))
                
                If rs_RelatedHoles.EOF Then Exit Do
                
                'This only occurs if Sidetrack linked to itself
                If rs_RelatedHoles.fields("ParentHoleID").value = rs_RelatedHoles.fields("HoleID") Then
                     Exit Do
                End If
            Else
                    Exit Do
            End If
        Loop
        rs_RelatedHoles.Close
        Set rs_RelatedHoles = Nothing
    End If
    
    GetParentHoles = ParentHoles
    
exit_sub:
    Exit Function
    
err_handler:
    'LogError Err.Number, Err.Description, "Main.UpdateParentHoles"
    Resume Next 'exit_sub

End Function
