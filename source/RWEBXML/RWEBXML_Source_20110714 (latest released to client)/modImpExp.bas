Attribute VB_Name = "modImpExp"
Option Explicit

'AS-20141219
'fix export process using dependency level of related tables



Public nExportedDataRows As Long

'Used for totals
Public nInserted As Long
Public nUpdated As Long
Public nErrors As Long

Public bCancelCopy As Boolean
Public colDescribedTable As Collection
Private colUnexpectedTables As New Collection
Public oXLateData As CTranslateParams
Public sTranslateFromAttribute As String
Private strIdentityHolder As String
Public IsSpecialCase As Boolean

Public IsUseUTF16Encoding As Boolean    '//ARS-Task39
Public IsProcessError As Boolean        '//ARS
Public LatestExportedTable As String    '//ARS

Public adrRelationLevel As ADODB.Recordset 'AS-20141219

Type typGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Dim retGUID As typGUID
Declare Function CoCreateGuid Lib "OLE32.DLL" (retGUID As typGUID) As Long


'==========================================================================
'CreateGUID
'Desc: Create a GUID
'==========================================================================
Function CreateGUID() As String
Dim rc As Long
Dim bytGUID() As Byte
Dim strGUID1 As String
Dim strGUID2 As String
Dim strGUID3 As String
Dim strGuid As String
Dim i As Integer

    rc = CoCreateGuid(retGUID)
    
    If rc = 0 Then
        strGUID1 = Right$(String(8, "0") & Hex$(retGUID.Data1), 8)
        strGUID2 = Right$(String(4, "0") & Hex$(retGUID.Data2), 4)
        strGUID3 = Right$(String(4, "0") & Hex$(retGUID.Data3), 4)
    
        strGuid = "{" & strGUID1 & "-" & strGUID2 & "-" & strGUID3 & "-"
        strGUID1 = ""
        
        For i = 0 To 7
            strGUID1 = strGUID1 & Right$("00" & Hex$(retGUID.Data4(i)), 2)
        Next i
        CreateGUID = strGuid & Mid$(strGUID1, 1, 4) & "-" & Mid$(strGUID1, 5) & "}"
    Else
        CreateGUID = "{00000000-0000-0000-0000-000000000000}"
    End If

End Function


'==========================================================================
'ImportNode
'==========================================================================
Public Sub ImportNode(ByRef objTableNode As IXMLDOMNode)
Dim strTableName As String
Dim strOldName As String
Dim IsLookup As Boolean

    ' ## Get the table name
    strTableName = objTableNode.nodeName
    
    ' ## Strip off the front _LOOKUP_
    If Left$(strTableName, 8) = "_LOOKUP_" Then
        IsLookup = True
        strTableName = Mid$(strTableName, 9)
    End If
    
    ' ## Give the user some feedback
    strOldName = frmImport.lblProcess.Caption
    If Not strOldName = "Processing... " & strTableName Then
        frmImport.lblProcess.Caption = "Processing... " & strTableName
    End If
    
    ' ## Loop through all the rows contained within this node
    LoopThroughNodeRows objTableNode, strTableName, IsLookup
End Sub


'==========================================================================
'LoopThroughNodeRows
'Desc: Continue processing the importing of nodes from the XML file.
'However at this stage, we know we are given the table name and we know
'that we are processing this value. This subroutine will set and release the
'table IDENTITY status, initialise the lookup collections, determine the
'primary fields and most importantly loop through each of the rows within
'a table/node (from the XML import file).
'==========================================================================
Private Sub LoopThroughNodeRows(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, ByVal IsLookup As Boolean)
Dim objRS As ADODB.Recordset
Dim lngRows As Long
Dim lngProgress As Long
Dim lngErrorNum As Long
Dim blnUseIdentity As Boolean
Dim strKeyColName As String
Dim strErrDescription As String
Dim colPKeys As Collection

On Error GoTo err_handler
    
    
    'AS-20141218 just to catch Wireline tables
      If strTableName = "Wireline_Header_Table" Or strTableName = "Wireline_Run_Table" Then
          Debug.Print strTableName
      End If
        
        
    'Check that no table has the identity on for the SQL table (if so turn it off)
    If Not (strIdentityHolder = "") Then blnUseIdentity = SetIdentity(strIdentityHolder, "OFF")
    
    'Set identity on for the SQL table (allows us to insert identities directly)
    blnUseIdentity = SetIdentity(strTableName, "ON")
   
    'Initialise each collection separately as step-by-step verification that all have been taken care of
    If IsLookup Then modLUCollections.InitLookupTranslationCollection strTableName
    
    'Determine Primary Key fields using a built-in SQL Server stored procedure
    Set colPKeys = New Collection
    Set objRS = New ADODB.Recordset
    modMain.ConnectionOpen cnImp
    
    'AS-20140623
    If DEBUG_ON Then
      AddToErrorLog "modImpExp.LoopThroughNodeRows: " & cnImp.Properties("Initial Catalog")
    End If
    
    objRS.Open "sp_pkeys '" & strTableName & "'", cnImp, adOpenForwardOnly, adLockReadOnly
    If objRS.State = adStateOpen Then
        If Not objRS.EOF Then
            Do While Not objRS.EOF
                strKeyColName = objRS.Fields("COLUMN_NAME").Value
                colPKeys.Add strKeyColName
                objRS.MoveNext
            Loop
        End If
    End If
    
    'Loop through all the rows within the table. For example, if this is the _LOOKUP_LU_Formations table
    'then each formation has been previously entered in the XML file within separate <ROW> tags.
    For lngRows = 0 To objTableNode.childNodes.length - 1
        modMain.lngSuperRowCount = modMain.lngSuperRowCount + 1
        'NEW: If an error occurs then just jump to the next row rather than
        'bailing right out of the subroutine.
        On Error GoTo NextRowItem
        If strTableName = "Well_User_Sec" Then 'Don't update well security table
            GoTo NextRowItem
        End If
        
        
        
        
        ImportIndividualChildNode objTableNode, strTableName, IsLookup, colPKeys, lngRows, _
        strKeyColName, blnUseIdentity
NextRowItem:
        If Not Err.Number = 0 Then
            'An error has occurred so we want to log it. The error description is placed into
            'a string because otherwise the properties of the Err object get reset and we cannot
            'access the correct description again.
            strErrDescription = Err.Description
            lngErrorNum = Err.Number
            Select Case lngErrorNum
            Case 94
                AddToErrorLog "Error 94: There is a NULL value in your database in the " _
                & strTableName & " table."
                nErrors = nErrors + 1
            Case -2147217873
                'Primary key violation
                If modMain.DEBUG_ON Then
                    AddToErrorLog "(ImportKnownNode-[RowError]) Err: " & CStr(lngErrorNum) & " - " & Err.Description
                    AddToErrorLog "Problem with row: " & lngRows
                    nErrors = nErrors + 1
                End If
            Case Else
                If modMain.DEBUG_ON Then
                    AddToErrorLog "(ImportKnownNode-[RowError]) Err: " & CStr(lngErrorNum) & " - " & Err.Description
                    AddToErrorLog "Problem with row: " & lngRows
                    If InStr(LCase(strErrDescription), "identity property") > 0 Then
                        AddToErrorLog "Current Identity Holder: " & strIdentityHolder
                    End If
                    nErrors = nErrors + 1
                End If
            End Select
        End If
        
        '************************************************
        'Give feedback and show update on progressbar.
        '************************************************
        On Error Resume Next
                
        'Work out current progress as a percentage
        lngProgress = CLng(((modMain.lngSuperRowCount + 1) / nExportedDataRows) * 100)
        
        'Only update if value changed to reduce flickering
        If Not frmImport.ProgressBar1.Value = lngProgress Then
            frmImport.ProgressBar1.Value = lngProgress
            frmImport.ProgressBar1.Refresh
            DoEvents
        End If
    Next
    
exit_sub:
    'This should be switched off even if an error has occured.
    'Because only one table can have IDENTITY_INSERT switched ON at any one time
    'we must release this condition to allow the other tables to be set. We don't
    'care about the returned value at this stage as this is merely good housekeeping.
    blnUseIdentity = SetIdentity(strTableName, "OFF")
    
    Exit Sub
   
err_handler:
    strErrDescription = Err.Description
    If modMain.DEBUG_ON Then
        AddToErrorLog "(LoopThroughNodeRows) Err: " & Err.Number & " - " & strErrDescription
        nErrors = nErrors + 1
    End If
    Resume exit_sub
End Sub


'==========================================================================
'ImportIndividualChildNode
'==========================================================================
Private Sub ImportIndividualChildNode(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, _
ByVal IsLookup As Boolean, ByVal colPKeys As Collection, ByVal lngRows As Long, _
ByVal strKeyColName As String, ByRef blnUseIdentity As Boolean)

Dim strColumnList As String
Dim strColumnValList As String
Dim lChildren As Long
Dim blnUpdate As Boolean
Dim blnHasUpdate As Boolean
Dim sRecSQL As String
Dim sXMLKeyColVal As String

Dim bBoolVal As Boolean
Dim lProgress As Long
Dim varNodeValue As Variant
Dim ChildRow As IXMLDOMElement

Dim strDBColValue As String

Dim iVar As Long
Dim objRS As ADODB.Recordset
Dim sTransCatID As String
Dim sTransCatMainID As String
Dim sTransBasinID As String
Dim sSTCodeType As String
Dim sTranLogCodeID As String
Dim sTranLWDClassID As String
Dim sTranToolMeasTypeID As String
Dim sTranServiceCoID As String
Dim sTranToolMnemonicID As String
Dim sTranLithoTypeID As String
Dim strBestHumanID As String
Dim strLogMsg As String
Dim GeometryTypeID As String
Dim GeometryTypeCode As Long
Dim GeometryDescr As String
Dim blnExitRow As Boolean
Dim blnDoElements As Boolean
Dim blnChildrenTraversed As Boolean


'For the logging of updates
Dim strColName As String
Dim lngColumns As Long
Dim intMaxAttributes As Integer
Dim dataNode As IXMLDOMNode

'For error handling
Dim lngErrorNum As Long
Dim strErrDescription As String

On Error GoTo err_handler

Set ChildRow = objTableNode.childNodes(lngRows)
    
    'Process child nodes before parent on some tables due to dependencies. Currently
    'this case only arises for table MUD_DATA but others may be added at a later date.
    If strTableName = "LWD_HEADER" Then
        'For those nodes that themselves contain child nodes we recursively loop through
        'the whole importing node routine.
        If objTableNode.hasChildNodes Then
            If objTableNode.childNodes(lngRows).hasChildNodes Then
                For lChildren = 0 To objTableNode.childNodes(lngRows).childNodes.length - 1
                    'If objTableNode.childNodes(lChildren).hasChildNodes Then
                    If objTableNode.childNodes(lngRows).childNodes(lChildren).hasChildNodes Then
                        If objTableNode.childNodes(lngRows).childNodes(lChildren).nodeName = "MUD_DATA" Then
                            'NOTE: recursive function call here
                            ImportNode objTableNode.childNodes(lngRows).childNodes(lChildren)
                        End If
                    End If
                Next
            End If
        End If
    End If
    
    
    'The following lines are for debugging purposes and are frequently used/modified
    'when testing this important subroutine. (RF)
    'If modMain.DEBUG_ON Then AddToErrorLog "ChildRow.XML: " & ChildRow.xml
'    If strTableName = "Well_Formation_Tops_Table" And ChildRow.getAttribute("FormationID") = "4945" Then Stop
    'If strTableName = "LU_Cat_Minor" And ChildRow.getAttribute("CatMinorName") = "H2S" Then Stop
    'If InStr(UCase(strTableName), "MNEMONICS") > 0 Then Stop
    
    'Initialize our values here
    strColumnList = ""
    strColumnValList = ""
    blnUpdate = False
    blnHasUpdate = False
    blnExitRow = False
    
    'Take a different path depending on whether this is a lookup or not
    If IsLookup Then
        'Get the XML key column value
        sXMLKeyColVal = GetTheXMLKeyColVal(ChildRow, strTableName, strKeyColName, colPKeys)
        
        'Compare the database and the XML file (end row if returns true)
        blnExitRow = LookupComparison(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute, blnUpdate, _
        sRecSQL, sXMLKeyColVal, lProgress, objRS, True)
        
        'I would like to remove this condition. This would allow each row to have column level comparison.
        If blnExitRow Then GoTo EndThisRowData
    Else
        'Get our SQL code
        sRecSQL = GetNonLU_SQL(ChildRow, strTableName, strKeyColName, colPKeys, sXMLKeyColVal)
        
        'Check to see if exists which would indicate a possible update if it does
        If sRecSQL <> "" Then
            Set objRS = New ADODB.Recordset
            objRS.Open sRecSQL, cnImp, adOpenKeyset, adLockOptimistic
            If objRS.State = adStateOpen Then
                If Not (objRS.EOF = True) Then
                    'This row exists already. Possibly update the data if other values have changed.
                    blnUpdate = True
                Else
                    'Does not exist in destination database so definitely insert
                    blnUpdate = False
                End If
            End If
        End If
    End If
    
    
    'Only update if permitted by ops geo and if table is a lookup.
    If IsLookup And blnUpdate Then
        blnDoElements = frmImport.chkAllowUpdates2LU
    Else
        blnDoElements = True
    End If
    
    'Loop through all elements.
    blnExitRow = False
    If blnDoElements Then
        'Clear the comparison collections
        ClearComparisonCols
        
        'Loop through the elements
        LoopThroughAllElements objTableNode, ChildRow, objRS, strTableName, lngRows, varNodeValue, _
        blnUpdate, blnHasUpdate, strColumnList, strColumnValList, IsLookup, blnExitRow
    End If
    
    If blnExitRow Then GoTo EndThisRowData
    
    'Double check if update allowed
    If IsLookup And blnUpdate Then
        If frmImport.chkAllowUpdates2LU And blnHasUpdate Then
            If modMain.blnAlwaysUpdate = False Or (strTableName = "LU_Basins" And Not IsBasinNameMatch) Then
                'Prepare the information to allow the user to compare the lookup entries
                frmAllowUpdate.SetTableText strTableName
                
                'Show the actual form to the user
                frmAllowUpdate.Show vbModal, frmImport
                frmImport.Refresh
                DoEvents
                
                'Act upon the result
                blnHasUpdate = modMain.blnAllowThisUpdate
                
                'Check for special case inserts (these are only for LU_Basins table)
                If modMain.blnSpecialCaseInsert Then
                    'Set the insert flag
                    blnUpdate = False
                    
                    'Loop through the elements
                    LoopThroughAllElements objTableNode, ChildRow, objRS, strTableName, lngRows, varNodeValue, _
                    blnUpdate, blnHasUpdate, strColumnList, strColumnValList, IsLookup, blnExitRow
                    
                    'Add to the special case collection
                    modMain.colSpecialCaseBasins.Add ChildRow.getAttribute("BasinID")
                End If
            End If
        Else
            blnHasUpdate = False
        End If
    End If
    
    If blnUpdate Then
        ' ## Update the existing row in the database
        If blnHasUpdate Then
            On Error Resume Next
            objRS.Update
            If Err.Number <> 0 Then
                Select Case Err.Number
                Case -2147217873: 'Violation of PRIMARY KEY constraint
                Case -2147217900: 'Cannot update identity column
                Case Else
                    modLogFile.AddToErrorLog Err.Number & ": " & Err.Description & _
                    " while updating table: " & strTableName & " [ImportIndividualChildNode]"
                    nErrors = nErrors + 1
                End Select
            Else
                'Populate log file with update information.
                modLogFile.AddToUpdateLog "Update to table: " & strTableName & ": \cf1\b " & GetBestHumanID(ChildRow, strTableName, strKeyColName, IsLookup, sTranslateFromAttribute) & "\cf0\b0  \par"
                
                'Set the maximum number of attributes
                intMaxAttributes = modMain.colFieldNames.Count
                
                'Loop through each attribute of the node/row being updated
                For lngColumns = 1 To intMaxAttributes
                    'Only show the different values
                    If modMain.colDBValues.Item(lngColumns) <> modMain.colXMLValues.Item(lngColumns) Then
                        strLogMsg = "In column '" & modMain.colFieldNames.Item(lngColumns) & "' "
                        strLogMsg = strLogMsg & "the original value '\b " & modMain.colDBValues.Item(lngColumns) & "\b0 ' "
                        strLogMsg = strLogMsg & "was replaced with '\b " & modMain.colXMLValues.Item(lngColumns) & "\b0 '"
                        strLogMsg = strLogMsg & " \par "
                        modLogFile.AddToUpdateLog strLogMsg
                    End If
                Next
                modLogFile.AddToUpdateLog "___________________________________________________________________ \par \par"
                
                nUpdated = nUpdated + 1
            End If
        End If
    Else
        ' ## Insert a new row in the database
        
        'For all tables other than GeometryTypes we set the table to allow
        'an identity value to be explicitly inserted without SQL Server giving
        'a warning if that table supports the IDENTITY.
        If Not (strIdentityHolder = strTableName) Then
            blnUseIdentity = SetIdentity(strIdentityHolder, "OFF")
            blnUseIdentity = SetIdentity(strTableName, "ON")
        End If
        
        'Get a good human readable ID for the logs
        On Error Resume Next
        strBestHumanID = ""
        strBestHumanID = GetBestHumanID(ChildRow, strTableName, strKeyColName, IsLookup, sTranslateFromAttribute)
        
        'Actually insert row in destination database
        InsertNewItem objTableNode, strTableName, strKeyColName, strColumnList, strColumnValList, lngRows, True, strBestHumanID
    End If
        
   
    On Error GoTo err_handler
    
    
    'For those nodes that themselves contain child nodes we recursively loop through
    'the whole importing node routine.
    If objTableNode.hasChildNodes Then
        If objTableNode.childNodes(lngRows).hasChildNodes Then
            For lChildren = 0 To objTableNode.childNodes(lngRows).childNodes.length - 1
                'If objTableNode.childNodes(lChildren).hasChildNodes Then
                If objTableNode.childNodes(lngRows).childNodes(lChildren).hasChildNodes Then
                    If Not objTableNode.childNodes(lngRows).childNodes(lChildren).nodeName = "MUD_DATA" Then
                        'NOTE: recursive function call here
                        ImportNode objTableNode.childNodes(lngRows).childNodes(lChildren)
                    End If
                End If
            Next
        End If
    End If
    
         
EndThisRowData:
    Exit Sub
    
err_handler:
    'Get the system error values
    strErrDescription = Err.Description
    lngErrorNum = Err.Number
    
    'Log the error
    Select Case lngErrorNum
        Case 94
            AddToErrorLog "Error 94: There is a NULL value in your XML file in the " _
            & strTableName & " table. You should check the R-WEB database where this XML file was generated."
            nErrors = nErrors + 1
        Case Else
            If modMain.DEBUG_ON Then
                AddToErrorLog "(ImportIndividualChildNode) Err: " & Err.Number & " - " & Err.Description
                nErrors = nErrors + 1
            End If
    End Select
    Exit Sub
End Sub


'=========================================================================
'IsBasinNameMatch
'Desc: Loops through the collections to see if the Basin names are
'identical and returns the result.
'=========================================================================
Public Function IsBasinNameMatch() As Boolean
Dim intCount As Integer
Dim blnMatch As Boolean
On Error Resume Next

    'Initialize the return value
    blnMatch = False
    
    For intCount = 1 To modMain.colFieldNames.Count
        'Only compare the columns for the basin name
        If modMain.colFieldNames.Item(intCount) = "Basin_Name" Then
            If modMain.colDBValues.Item(intCount) = modMain.colXMLValues.Item(intCount) Then blnMatch = True
        End If
    Next
    
    'Return the result
    IsBasinNameMatch = blnMatch
End Function


'==========================================================================
'ClearComparisonCols
'Desc: Clear the comparison collections.
'==========================================================================
Private Sub ClearComparisonCols()
Dim intCount As Integer
On Error Resume Next
    For intCount = modMain.colFieldNames.Count To 1 Step -1
        modMain.colFieldNames.Remove (intCount)
        modMain.colDBValues.Remove (intCount)
        modMain.colXMLValues.Remove (intCount)
    Next
End Sub

'==========================================================================
'LoopThroughAllElements
'Desc: Loop through each of the individual attributes within a single <ROW>
'tag of the XML file. Extract data that needs to be placed into database and
'prepare variables and collections for inserting or updating.
'==========================================================================
Private Sub LoopThroughAllElements( _
ByRef objTableNode As IXMLDOMNode, _
ByRef ChildRow As IXMLDOMElement, _
ByRef objRS As ADODB.Recordset, _
ByVal strTableName As String, _
ByVal lngRows As Long, _
ByRef varNodeValue As Variant, _
ByVal blnUpdate As Boolean, _
ByRef blnHasUpdate As Boolean, _
ByRef strColumnList As String, _
ByRef strColumnValList As String, _
ByVal IsLookup As Boolean, _
ByRef blnExitRow As Boolean)

'Local variables declared
Dim strColName As String
Dim strDBValue As String
Dim lngColumns As Long
Dim intMaxAttributes As Integer
Dim dataNode As IXMLDOMNode
Dim ChildFormationRow As IXMLDOMElement

'debugging purposes only (2 lines of code)
On Error Resume Next
'The following code are for debugging purposes only. It SHOULD be commented at release version!!!!!
'If strTableName = "tblMLData" And ChildRow.getAttribute("MLDAuto") = "{0001B81C-9137-4DA2-8BE3-303735D3D13D}" Then Stop
On Error GoTo SkipColumn

    'Set the maximum number of attributes less one (for zero based index)
    'intMaxAttributes = objTableNode.childNodes(lngRows).Attributes.length - 1
    intMaxAttributes = ChildRow.Attributes.length - 1
    
    'Loop through each attribute of the node
    For lngColumns = 0 To intMaxAttributes
        'Set dataNode = objTableNode.childNodes(lngRows).Attributes(lngColumns)
        Set dataNode = ChildRow.Attributes(lngColumns)
        strColName = dataNode.nodeName
    
        'Keep the current database entry
        strDBValue = ""
        If Not IsNull(objRS) Then
            On Error Resume Next
            strDBValue = objRS.Fields(strColName).Value
            On Error GoTo SkipColumn
        End If
        
        'Special cases to ignore (not worth bothering the ops geo about)
        If strTableName = "GeometryTypes" And strColName = "GeometryTypeCode" Then GoTo SkipColumn
        If strTableName = "ShortCut_Table" And strColName = "SCID" Then GoTo SkipColumn
    
        varNodeValue = DecodeXML(dataNode.nodeValue)
       
        'When inserting new entries make sure to use the Well_Table's DataSourceID.
        If Not blnUpdate Then
           If InStr(1, strColName, "DataSourceID", vbTextCompare) <> 0 Then
              varNodeValue = Cur_DataSource
           End If
        End If
        
        'Skip over updating GUIDs (in most cases) or identifiers
        If blnUpdate Then
            If IsGuid(varNodeValue) Then
                Select Case strTableName
                Case "LU_Cat_Primary":
                Case Else
                    GoTo SkipColumn
                End Select
            Else
                'Handle the Basins table
                If strTableName = "LU_Basins" Then
                    If strColName = "BasinID" Then GoTo SkipColumn
                End If
                
                'Handle the Formations table
                If strTableName = "LU_Formations" Then
                    If strColName = "FormationID" Then GoTo SkipColumn
                End If
            End If
        End If
        
        'Specially modify the FormationID value so that the translation object can also see
        'which basin it needs to translate too.
        If strTableName = "Well_Formation_Tops_Table" And (dataNode.nodeName = "FormationID") Then
           Set ChildFormationRow = objTableNode.childNodes(lngRows)
           varNodeValue = varNodeValue + "{Bas}" + ChildFormationRow.getAttribute("BasinID")
        End If

        'Check for Translation Mappings
        If TranslateMapping(strTableName, dataNode.nodeName, varNodeValue) = True Then
            If varNodeValue = "" Then
                'Lookup record doesn't exist so skip link
                blnExitRow = True
                Exit Sub
            End If
        End If
    
        If blnUpdate Then
           PrepareToUpdateRow objRS, blnHasUpdate, strColName, varNodeValue
        Else
           PrepareToInsertRow IsLookup, strTableName, strColName, strColumnList, _
           strColumnValList, lngColumns, varNodeValue, ChildRow, blnExitRow
        End If

SkipColumn:
        'Append the values of EVERY column for comparison message (frmAllowUpdate)
        modMain.colFieldNames.Add strColName
        modMain.colDBValues.Add strDBValue
        modMain.colXMLValues.Add varNodeValue
    Next lngColumns
End Sub



'==========================================================================
'ExportTable
'==========================================================================
Public Sub ExportTable(ByVal strTableName As String, Optional ByVal IsLookup As Boolean = False)
   frmExport.lblProcess.Caption = "Exporting [" & strTableName & "]"
   LatestExportedTable = strTableName   '##
   DoEvents
   
   nExportedDataRows = nExportedDataRows + ExportTheTable(strTableName, , IsLookup)
End Sub


'==========================================================================
'ExportTheTable
'==========================================================================
Public Function ExportTheTable(ByVal strTableName As String, Optional ByVal sExpSQL As String = "", Optional ByVal IsLookup As Boolean = False) As Long
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim lVar As Long
Dim sField As String
Dim sFieldName As String
Dim lExportRows As Long

Dim strXML As String

'//xml tag flag
Dim isTableTagClosed As Boolean        '##
Dim isOpeningRowTagClosed As Boolean   '##
Dim isClosingRowTagClosed As Boolean   '##

   On Error GoTo err_handler
   
   'lblProcess.Caption = "Exporting [" & strTableName & "]"
   'DoEvents
   
   '**************** Call function to filter lookups here (RF) ***********************
   'NOTE: The following comment is pseudocode only and the subroutine has not been written - yet. (RF)
   'If IsLookup Then FilterLookups(strTableName)
   
   '## if previous process was error, no more table will be processed
   If IsProcessError Then GoTo exit_function
   
   If sExpSQL = "" Then
      sSQL = "SELECT * FROM " & strTableName ' WHERE Project_ID=" & SqlChar(sProjectID)
   Else
      sSQL = sExpSQL
   End If
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State <> adStateClosed Then
      
      '## flag default value
      isTableTagClosed = False
      isOpeningRowTagClosed = False
      isClosingRowTagClosed = False
      
      
      If IsLookup Then
         oTS.WriteLine "<" & "_LOOKUP_" & strTableName & ">"
      Else
         oTS.WriteLine "<" & strTableName & ">"
      End If
      
      Do While Not rs.EOF
      'If Not rs.EOF Then
         
         
         '## for test only
         '## ARS 20110826
'         If rs.AbsolutePosition = 50 Then
'            GoTo exit_function
'         End If
         '## for test only
         
         
         'sProjectID = rs.Fields(0).Value
         
         'oTS.Write "<" & strTableName & "_ROW "  '"<ROW "
         'oTS.Write "<ROW "
         strXML = "<ROW "
         
         For lVar = 0 To rs.Fields.Count - 1
         
            If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
               sFieldName = rs.Fields(lVar).Name
               
               If sFieldName <> "rowguid" Then
                  If Not IsNull(rs.Fields(lVar).Value) Then
                     sField = rs.Fields(lVar).Value
                     If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                        'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        strXML = strXML & " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                     ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                        'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        strXML = strXML & " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                     Else
                        
                        'Not replacing lookup of converting UOM
                        'oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                        strXML = strXML & " " & sFieldName & "=" & FormatXML(sField)
                        
'                        If NeedsUOM(sTable, sFieldName) Then
'                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
'                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
'                        Else
'                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
'                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
'                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                              Else
'                                 oTS.Write " " & sLookupVal
'                              End If
'                           End If
'                        End If
                     End If
                  End If
               End If
            End If
         Next
      
         'oTS.Write ">"
         'oTS.WriteLine ""
         'oTS.WriteLine ">"
         strXML = strXML & ">" & vbCrLf
         
         '##
         isOpeningRowTagClosed = True
      
         'nExportedDataRows = nExportedDataRows + 1
         lExportRows = lExportRows + 1
      
         'lNumRecs = lNumRecs + 1
         'lblNumRecs.Caption = CStr(lNumRecs)
         
         DoEvents
      
      
''''''   If Not bCancelCopy Then
'         CopyRelatedTables "Platforms", sPlatformID, True
''''''   End If
''''''   If Not bCancelCopy Then
''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
''''''   End If
''''''
''''''   If bCancelCopy Then
''''''      GoTo cancel_process
''''''   End If
      
          'oTS.WriteLine "</" & strTableName & "_ROW>"
          'oTS.WriteLine "</ROW>"
          strXML = strXML & "</ROW>"
          oTS.WriteLine strXML
          
          '##
          isClosingRowTagClosed = True
         
         rs.MoveNext

      'End If
      Loop
      
      If IsLookup Then
         oTS.WriteLine "</" & "_LOOKUP_" & strTableName & ">"
      Else
         oTS.WriteLine "</" & strTableName & ">"
      End If
      
      '##
      isTableTagClosed = True
      
   End If

exit_function:

   '//ARS 20110825
   '## if any of xml tag flag was false, then there is orphan tag
   '## export process should not continue
   If rs Is Nothing Then
      IsProcessError = True
   Else
      If rs.State = adStateClosed Then
         IsProcessError = True
      Else
         If (rs.RecordCount = 0) Then
               If Not isTableTagClosed Then
                  IsProcessError = True
               End If
            ElseIf Not (isTableTagClosed And isOpeningRowTagClosed And isClosingRowTagClosed) Then
                 '## set process-cancellation-flag to true, so next processes will be stopped
                 IsProcessError = True
         End If
      End If
   End If
   
   ReleaseObject rs
   RWEB_Close
   ExportTheTable = lExportRows
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, "modImpExp.ExportTheTable()"
   Resume exit_function
End Function


'========================================================================
'FormatXML function by Mike McPheat
'========================================================================
Public Function FormatXML(ByVal sTxt As String) As String

   sTxt = Replace(sTxt, "&", "&#x26;")   ' (&)  moved and modified by PB 16/01/2006
   sTxt = Replace(sTxt, "<", "&#x3c;")   ' (<)
   sTxt = Replace(sTxt, ">", "&#x3e;")   ' (>)
   sTxt = Replace(sTxt, "'", "&#x27;")   ' (')
   
   'The only Unicode characters below 32 that are allowed in XML are 9, 10,
   'and 13. This is an XML restriction, not XSLT.
   'so 25 will be replaced 39
   sTxt = Replace(sTxt, Chr$(25), "&#x27;")   ' (") '"&#x19;"   //ARS-20110826
   '----------------------------------------------------------------------
   
   sTxt = Replace(sTxt, Chr$(34), "&#x22;")   ' (")
   sTxt = Replace(sTxt, Chr$(148), "&#x94;")   ' (”)    'added by ARS 20110825
   sTxt = Replace(sTxt, Chr$(149), "&#x95;")    '       'added by ARS 20110825
   sTxt = Replace(sTxt, Chr$(150), "&#x96;")   '        'added by ARS 20110825
   sTxt = Replace(sTxt, Chr$(151), "&#x97;")   '        'added by ARS 20110825
   sTxt = Replace(sTxt, Chr$(176), "&#xb0;")   ' (")
   sTxt = Replace(sTxt, Chr$(177), "&#xb1;")   ' (")
   sTxt = Replace(sTxt, Chr$(178), "&#xb2;")   ' (")
   sTxt = Replace(sTxt, Chr$(179), "&#xb3;")   ' (")
   sTxt = Replace(sTxt, Chr$(180), "&#xb4;")   ' (")
   sTxt = Replace(sTxt, Chr$(181), "&#xb5;")   ' (")
   sTxt = Replace(sTxt, Chr$(182), "&#xb6;")   ' (")
   sTxt = Replace(sTxt, Chr$(183), "&#xb7;")   ' (")
   sTxt = Replace(sTxt, Chr$(184), "&#xb8;")   ' (")
   sTxt = Replace(sTxt, Chr$(185), "&#xb9;")   ' (")
   sTxt = Replace(sTxt, Chr$(186), "&#xba;")   ' (")
   sTxt = Replace(sTxt, Chr$(187), "&#xbb;")   ' (")
   sTxt = Replace(sTxt, Chr$(188), "&#xbc;")   ' (")
   sTxt = Replace(sTxt, Chr$(189), "&#xbd;")   ' (")
   sTxt = Replace(sTxt, Chr$(190), "&#xbe;")   ' (")
   sTxt = Replace(sTxt, Chr$(191), "&#xbf;")   ' (")    'added by ARS
'   sTxt = Replace(sTxt, vbCr, "&#x0D;")
'   sTxt = Replace(sTxt, vbLf, "&#x0A;")

   FormatXML = Chr$(34) & sTxt & Chr$(34)
End Function


'========================================================================
'OldDecodeXML function by Mike McPheat
'========================================================================
Public Function DecodeXML(ByVal sTxt As String) As String
'   If InStr(1, sTxt, "&") <> 0 Then
'      Stop
'   End If
   If InStr(1, sTxt, "&#x") = 0 Then
      If InStr(1, sTxt, vbLf, vbTextCompare) <> 0 Then
         sTxt = Replace(sTxt, vbLf, vbCrLf)
      End If
      GoTo end_function
   End If

   sTxt = Replace(sTxt, "&#x26;", "&")   ' (&)
   sTxt = Replace(sTxt, "&#x3c;", "<")  ' (<)
   sTxt = Replace(sTxt, "&#x3e;", ">")   ' (>)
   sTxt = Replace(sTxt, "&#x27;", "'")   ' (')
   'sTxt = Replace(sTxt, "&#x19;", Chr$(25))   ' (")
   sTxt = Replace(sTxt, "&#x22;", Chr$(34))   ' (")
   sTxt = Replace(sTxt, "&#x94;", Chr$(148))    '       'added by ARS 20110825
   sTxt = Replace(sTxt, "&#x95;", Chr$(149))    '       'added by ARS 20110825
   sTxt = Replace(sTxt, "&#x96;", Chr$(150))    '       'added by ARS 20110825
   sTxt = Replace(sTxt, "&#x97;", Chr$(151))   '        'added by ARS 20110825
   sTxt = Replace(sTxt, "&#xb0;", Chr$(176))   ' (°)
   sTxt = Replace(sTxt, "&#xb1;", Chr$(177))   ' (±)
   sTxt = Replace(sTxt, "&#xb2;", Chr$(178))   ' ()
   sTxt = Replace(sTxt, "&#xb3;", Chr$(179))   ' ()
   sTxt = Replace(sTxt, "&#xb4;", Chr$(180))   ' ()
   sTxt = Replace(sTxt, "&#xb5;", Chr$(181))   ' ()
   sTxt = Replace(sTxt, "&#xb6;", Chr$(182))   ' ()
   sTxt = Replace(sTxt, "&#xb7;", Chr$(183))   ' ()
   sTxt = Replace(sTxt, "&#xb8;", Chr$(184))   ' ()
   sTxt = Replace(sTxt, "&#xb9;", Chr$(185))   ' ()
   sTxt = Replace(sTxt, "&#xba;", Chr$(186))   ' ()
   sTxt = Replace(sTxt, "&#xbb;", Chr$(187))   ' ()
   sTxt = Replace(sTxt, "&#xbc;", Chr$(188))   ' ()
   sTxt = Replace(sTxt, "&#xbd;", Chr$(189))   ' ()
   sTxt = Replace(sTxt, "&#xbe;", Chr$(190))   ' ()
   sTxt = Replace(sTxt, "&#xbf;", Chr$(191))   ' ()     'added by ARS

'   sTxt = Replace(sTxt, "&#x0D;", vbCr)
'   sTxt = Replace(sTxt, "&#x0A;", vbCr)

'   If InStr(1, sTxt, "&#x", vbTextCompare) <> 0 Then
'      sTxt = Replace(sTxt, "&#x0A;", vbCrLf)
'   End If
'   If InStr(1, sTxt, vbLf, vbTextCompare) <> 0 Then
'      sTxt = Replace(sTxt, "&#x0A;", vbCrLf)
'   End If
'   If InStr(1, sTxt, vbCr, vbTextCompare) <> 0 Then
'      sTxt = Replace(sTxt, "&#x0A;", vbCrLf)
'   End If
'
'   If InStr(1, sTxt, "fluorescence", vbTextCompare) <> 0 Then
'      sTxt = Replace(sTxt, "&#x0A;", vbCrLf)
'   End If

end_function:
   DecodeXML = sTxt
End Function


'========================================================================
'DecodeXML
'Desc: This function will remove the standard XML CDATA tag from the
'unparsed text. This allows all characters from the database including
'acutes, accents, umlauts, etc. to be imported via XML without change.
'
'Note: Only the characters "<" and "&" are strictly illegal in XML. Apostrophes,
'quotation marks and greater than signs are legal, but it is a good habit to
'replace them. See: http://www.w3schools.com/xml/xml_cdata.asp
'
'For backwards compatibility there is also a check using the old
'manual decode function if no CDATA tag is found.
'Created by: Rob Francis
'Creation date: 28 April 2006
'========================================================================
'Public Function DecodeXML(ByVal sTxt As String) As String
'Dim strCleanText As String
'    If InStr(1, sTxt, "&lt;![CDATA[") Then
'        'Remove the opening CDATA tag
'        strCleanText = Replace(sTxt, "&lt;![CDATA[", "")
'
'        'Remove the closing CDATA tag
'        strCleanText = Replace(sTxt, "]]&gt;", "")
'
'        'Replace the 5 illegal XML characters (if any)
'        strCleanText = Replace(strCleanText, "&lt;", "<")
'        strCleanText = Replace(strCleanText, "&gt;", ">")
'        strCleanText = Replace(strCleanText, "&amp;", "&")
'        strCleanText = Replace(strCleanText, "&apos;", "'")
'        strCleanText = Replace(strCleanText, "&quot;", Chr$(34))
'    Else
'        'There is no CDATA tag (unexpected or perhaps old XML file) so try
'        'the old decode function before returning the string.
'        strCleanText = OldDecodeXML(sTxt)
'    End If
'
'    'Return the result
'    DecodeXML = strCleanText
'End Function


'========================================================================
'FormatXML
'Desc: This function will place the standard XML CDATA tag around the
'passed text. This allows all characters from the database including
'acutes, accents, umlauts, etc. to be imported via XML without change.
'Created by: Rob Francis
'Creation date: 28 April 2006
'========================================================================
'Public Function FormatXML(ByVal strText As String) As String
'    'Replace the 5 illegal XML characters (if any)
'    strText = Replace(strText, "<", "&lt;")
'    strText = Replace(strText, ">", "&gt;")
'    strText = Replace(strText, "&", "&amp;")
'    strText = Replace(strText, "'", "&apos;")
'    strText = Replace(strText, Chr$(34), "&quot;")
'
'    FormatXML = """&lt;![CDATA[" & strText & "]]&gt;"""
'End Function



Public Sub CopyRelatedTables(ByVal sParentTbl As String, ByVal RefColVal As String, ByVal bFirstPass As Boolean)
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim rsTemp As ADODB.Recordset

Dim sSQL As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim sDelTxt As String
Dim iFieldType As Long
Dim sNewPKeyID As String
Dim sOldPKeyID As String
'Dim rsWrite As ADODB.Recordset
Dim nlFields As Long
Dim lFieldNo As Long
'Dim oCopyID As CCopyID
Dim bReplaceID As Boolean
Dim sReplaceID As String
Dim lRecsAffected As Long
Dim bDescribeTable As Boolean
Dim iVar As Long
Dim sFieldName As String
Dim sField As String
Dim sLookupVal As String
Dim sLWD_MudID As String

   'AS-20141219
   If adrRelationLevel Is Nothing Then
      Set adrRelationLevel = GetRelationLevelTable
   End If

   On Error GoTo err_handler
   
   'AS-20141219: add pt.info as dummy integer column that can be updated later
   sSQL = "SELECT pt.name,fkt.name,ptc.name,fktc.name" _
      & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
      & " WHERE pt.id = fk.rkeyid " _
      & " AND fkt.id=fk.fkeyid " _
      & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
      & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
      & " AND pt.name = " & SqlChar(sParentTbl)
        
   sSQL = sSQL & " AND (fkt.name <> 'tblMLGasData' AND fkt.name<>'tblMLData' AND fkt.name <> 'Well_User_Sec') "
   
'   sSQL = sSQL & " AND (fkt.name <> 'People') "                         'Done
'   sSQL = sSQL & " AND (fkt.name <> 'BitRunData') "                     'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Contractors_Table') "              'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Cuttings_Description_Header_Table') " 'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Morning_Report_Table') "           'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Survey_Header_File') " '???????? What is this
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Abandonment_Plug_Table') "    'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Casing_Table') "              'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Formation_Tops_Table') "      'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Partner_Table') "             'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Targets_Table') "             'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Core_Header_Table') "              'Done
'   sSQL = sSQL & " AND (fkt.name <> 'LWD_HEADER') "                     'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Dir_Survey_Hdr') "                 'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Dir_Survey_Station') "             'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_Diary_Table') "               'Done
'   sSQL = sSQL & " AND (fkt.name <> 'Well_User_Sec') "      'Don't do this
   
'   sSQL = sSQL & " AND (fkt.name <> 'Wireline_Header_Table') "          'Done
'      sSQL = sSQL & " AND (fkt.name <> 'Wireline_Ops_Table') "          'Done
      sSQL = sSQL & " AND (fkt.name <> 'Wireline_Pressure_Gradient_Table') "          'Obsolete
'      sSQL = sSQL & " AND (fkt.name <> 'Wireline_Pressure_Data_Table') "   'Done
'      sSQL = sSQL & " AND (fkt.name <> 'WLPView') "          'Don't do this
   
'   sSQL = sSQL & " AND (fkt.name <> 'tblMcores') "                      'Done
'   sSQL = sSQL & " AND (fkt.name <> 'SWC_Shot_Table') "                 'Done
        
   If bFirstPass Then
      sSQL = sSQL & " AND (fkt.name <> 'Lessons_Learnt' AND fkt.name<>'Linked_Docs') "
   Else
      sSQL = sSQL & " AND (fkt.name = 'Lessons_Learnt' OR fkt.name='Linked_Docs') "
      sSQL = sSQL & " ORDER BY fkt.name "
   End If
   
   Set rsTemp = New ADODB.Recordset
   rsTemp.CursorLocation = adUseClient
   RWEB_Open
   rsTemp.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rsTemp.ActiveConnection = Nothing
   RWEB_Close
   
   
   'AS-20141219
   If (sParentTbl = "Wireline_Header_Table") Then
      Debug.Print sParentTbl
   End If
   Set rs = CreateOrderedRelatedTables(rsTemp)
   
   Do While Not rs.EOF And Not bCancelCopy
      DoEvents
      FKTable = rs.Fields(1).Value
'bDescribeTable = True

      For iVar = 1 To colDescribedTable.Count
         If FKTable = colDescribedTable(iVar) Then
            bDescribeTable = False
            Exit For
         End If
      Next
      
      If bDescribeTable Then
         colDescribedTable.Add FKTable
      End If
      
'If bDescribeTable Then
'Debug.Print
'Debug.Print FKTable & ", ";
'End If

      FKCol = rs.Fields(3).Value

      'If StrComp(FKTable, "tblMCores", vbTextCompare) = 0 Then
      '   Stop
      'End If
      'If StrComp(FKTable, "tblMCores", vbTextCompare) = 0 Then
      '   Stop
      'End If
      
'      If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
'         Stop
'      End If
      
      If StrComp(sParentTbl, "Well_Table", vbTextCompare) = 0 Then
         If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
            GoTo TryNext
         End If
         If (StrComp(FKTable, "Dir_Survey_Hdr", vbTextCompare) = 0) Then
            GoTo TryNext
         End If
      Else
         If StrComp(sParentTbl, "tblSidetrack", vbTextCompare) = 0 Then
            If (StrComp(FKTable, "Wireline_Pressure_Gradient_Table", vbTextCompare) = 0) Then
               GoTo TryNext
            End If
         End If
      End If
      
      
      If RefColVal <> "" Then
        
         sSQL = "SELECT c.Name,c.type " _
            & " FROM sysindexes i, sysobjects o, syscolumns c " _
            & " WHERE o.Name = " & SqlChar(FKTable) _
            & " AND (i.status & 0x800) = 0x800 " _
            & " AND o.ID = i.ID " _
            & " AND o.ID = c.ID " _
            & " AND c.Name=index_col (o.Name, i.IndID, 1)"
         Set rsData = New ADODB.Recordset
         rsData.CursorLocation = adUseClient
         RWEB_Open
         rsData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         Set rsData.ActiveConnection = Nothing
         RWEB_Close
         If Not rsData.EOF And Not bCancelCopy Then
            sKeyField = rsData.Fields(0).Value
            iFieldType = rsData.Fields(1).Value
            
            sSQL = "SELECT * FROM " & FKTable & " WHERE " & FKCol & " = "
            'sSQL = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
            If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
               sSQL = sSQL & SqlChar(RefColVal)
            Else
               sSQL = sSQL & RefColVal
            End If
            
            If FKTable = "Wireline_Run_Table" Then
               sSQL = sSQL & " ORDER BY Seq "
            ElseIf FKTable = "Wireline_Ops_Table" Then
               sSQL = sSQL & " ORDER BY  Event_Date_Time_From, Event_Time_From "
            End If
            
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            RWEB_Open
            rsData.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            RWEB_Close
            
'If bDescribeTable Then
'   nlFields = rsData.Fields.Count
'
'   For lFieldNo = 0 To nlFields - 1
'      If rsData.Fields(lFieldNo).Type = adDouble Then
'         Debug.Print rsData.Fields(lFieldNo).Name & ", ";
'      End If
'   Next
'End If
'bDescribeTable = False
            
            If Not (rsData.BOF And rsData.EOF) Then 'Check if data exist
            
            oTS.WriteLine "<" & FKTable & ">"

            Do While Not rsData.EOF And Not bCancelCopy
                     
                     
               frmExport.lblProcess.Caption = "Exporting [" & FKTable & "] " & rsData.AbsolutePosition & " of " & rsData.RecordCount
               DoEvents
               
               'iFieldType (37) = uniqueidentifier
               'sNewPKeyID = CreateGUID
               sOldPKeyID = rsData.Fields(sKeyField).Value
               
               'colCopyID.Add sOldPKeyID, sNewPKeyID
               'If StrComp(FKTable, "tblSidetrack", vbTextCompare) = 0 Then
               '   colCopySidetrackIDs.Add sOldPKeyID, sNewPKeyID
               'End If
               
'               Set rsWrite = New ADODB.Recordset
'               rsWrite.CursorLocation = adUseClient
'               sSQL = "SELECT * FROM " & FKTable & " WHERE " & FKCol & " = "
'               sSQL = sSQL & SqlChar(sNewPKeyID)
'               rsWrite.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
'
'               rsWrite.AddNew
               
               
               nlFields = rsData.Fields.Count
                     
         'oTS.Write "<" & FKTable & "_ROW "
         oTS.Write "<ROW "
                     
               For lFieldNo = 0 To nlFields - 1
''''                  If rsData.Fields(lFieldNo).Name <> "rowguid" Then
''''
''''                     If Not IsNull(rsData.Fields(lFieldNo).Value) Then
''''
''''                        If rsData.Fields(lFieldNo).Name = sKeyField Then
''''                           'rsWrite.Fields(lFieldNo).Value = sNewPKeyID
''''                           rsWrite.Fields(lFieldNo).Value = rsData.Fields(lFieldNo).Value
''''                           'sOldPKeyID = rsData.Fields(lFieldNo).Value
''''                        ElseIf rsData.Fields(lFieldNo).Name = FKCol Then '"WellID" Then
''''                           rsWrite.Fields(lFieldNo).Value = RefColVal 'sNewWellID
''''                        Else
''''                           If rsData.Fields(lFieldNo).Type = adGUID And (StrComp(FKTable, "tblSidetrack", vbTextCompare) <> 0) Then
''''                              'First check for replacement ID
''''                              bReplaceID = False
''''                              sReplaceID = rsData.Fields(lFieldNo).Value
'''''                              For Each oCopyID In colCopyID
'''''                                 If sReplaceID = oCopyID.OldID Then
'''''                                    sReplaceID = oCopyID.NewID
'''''                                    Exit For
'''''                                 End If
'''''                              Next
''''                              rsWrite.Fields(lFieldNo).Value = sReplaceID
''''                           Else
''''                              'If FKTable <> 1 Then
''''                              If rsData.Fields(lFieldNo).Type <> adBinary Then
''''
''''                                    rsWrite.Fields(lFieldNo).Value = rsData.Fields(lFieldNo).Value
''''
''''                              Else
''''                                 If StrComp(FKTable, "BitRunData", vbTextCompare) <> 0 Then
''''                                    MsgBox FKTable & "." & rsData.Fields(lFieldNo).Name & " [adBinary]"
''''                                    rsWrite.Fields(lFieldNo).Value = rsData.Fields(lFieldNo).Value
''''                                 Else
''''                                    If StrComp(rsData.Fields(lFieldNo).Name, "SeqNo", vbTextCompare) <> 0 Then
''''                                       MsgBox FKTable & "." & rsData.Fields(lFieldNo).Name & " [adBinary]"
''''                                       rsWrite.Fields(lFieldNo).Value = rsData.Fields(lFieldNo).Value
''''                                    End If
''''                                 End If
''''                              End If
''''                           End If
''''                        End If
''''                     End If
''''                  End If
                  If rsData.Fields(lFieldNo).Type <> 128 And (rsData.Fields(lFieldNo).Type <> 205) Then
                     sFieldName = rsData.Fields(lFieldNo).Name
                     
                     If sFieldName <> "rowguid" Then
                        If Not IsNull(rsData.Fields(lFieldNo).Value) Then
                           sField = rsData.Fields(lFieldNo).Value
                           If rsData.Fields(lFieldNo).Type = adDBTimeStamp Then  '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rsData.Fields(lFieldNo).Value, "dd-Mmm-yyyy hh:nn:ss"))
                           ElseIf rsData.Fields(lFieldNo).Type = adDBDate Then   '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rsData.Fields(lFieldNo).Value, "dd-Mmm-yyyy"))
                           Else
                              'If InStr(1, sField, vbCr) > 0 Then
                              '   'oTS.Write " <![CDATA[" & sFieldName & "=" & FormatXML(sField) & "]]>"
                              'Else
                                 '//ARS-Task39
                                'cannot directly assign array of byte into oTS.Write
                                'so we use FormatUnicode function to translate the original string from sqlquery
                                'that already translate unicode char into "?" -> array of byte -> unicode char/string
                                'original string -> array of byte -> unicode string.
                                If IsUseUTF16Encoding Then
                                    sField = FormatUnicode(sField)
                                End If
                                    
                                oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                              'End If
                              
                              'Don't bother with Lookup replacement or UOM conversion
                                    
'                              If NeedsUOM(FKTable, sFieldName) Then
'                                 'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
'                                 'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(FKTable, sFieldName, rsData.Fields(lFieldNo).Value), "0.000") & " (" & cu.Label(FKTable, sFieldName) & ")")
'                                 oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(FKTable, sFieldName, rsData.Fields(lFieldNo).Value), "0.00000")) ' & " (" & cu.Label(FKTable, sFieldName) & ")")
'                              Else
'                                 If Not ReplaceWithLookup(FKTable, sFieldName, sField, sLookupVal) Then
'                                    oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                                 Else
'                                    oTS.Write " " & sLookupVal
'                                 End If
'                              End If
                           End If
                        End If
                     End If
                  End If
               Next
                 
               'rsWrite.Update
'bDescribeTable = False

               
         oTS.WriteLine ">"
               
         nExportedDataRows = nExportedDataRows + 1
               
               If StrComp(FKTable, "LWD_HEADER") = 0 Then
                  CopyLWD_MudDataTables rsData.Fields("MudData_ID").Value
               End If
               
               
               
               If (StrComp(FKTable, "Platform_Slots") <> 0) And (StrComp(FKTable, "tblMLGasData") <> 0) And (StrComp(FKTable, "tblMLData") <> 0) And (StrComp(FKTable, "Well_Formation_Tops_Table") <> 0) And (StrComp(FKTable, "Wireline_Mud_Table") <> 0) Then
                  If Not bCancelCopy Then
                     'CopyRelatedTables FKTable, sOldPKeyID, sNewPKeyID, bFirstPass
                     
                     CopyRelatedTables FKTable, sOldPKeyID, bFirstPass
                  End If
               End If
               
               'oTS.Write "</" & FKTable & "_ROW>"
               oTS.Write "</ROW>"
               oTS.WriteLine ""
               
               rsData.MoveNext
            
            Loop
            
            oTS.WriteLine "</" & FKTable & ">"
            
            End If   'If Not (rsData.BOF And rsData.EOF) Then 'Check if data exist
            
         End If
            
'         If StrComp(FKTable, "tblSidetrack", vbTextCompare) = 0 Then
'            For Each oCopyID In colCopySidetrackIDs
'               lRecsAffected = 0
'               cnRweb.Execute "UPDATE tblSidetrack SET ParentHoleID=" & SqlChar(oCopyID.NewID) & " WHERE ParentHoleID=" & SqlChar(oCopyID.OldID) & " AND WellID=" & SqlChar(colCopyID(1).NewID), lRecsAffected
'            Next
'         End If
        
      End If

TryNext:
      rs.MoveNext
    
   Loop

   
'SELECT c.Name,c.type
'FROM sysindexes i, sysobjects o, syscolumns c
'WHERE o.Name = 'tblSidetrack'
'AND (i.status & 0x800) = 0x800
'AND o.ID = i.ID
'AND o.ID = c.ID
'AND c.Name=index_col (o.Name, i.IndID, 1)

'SELECT * FROM tblSidetrack WHERE WellID='0D27AC1F-67A6-4B24-A033-86A0A5CB076E'
exit_sub:
   'ReleaseObject rsWrite
   ReleaseObject rsData
   ReleaseObject rs
   Exit Sub

err_handler:
'    lNavErrNo = Err.Number
'    sNavErrSrc = Err.Source
'    sNavErrDesc = Err.Description
'    sNavErrHelpFile = Err.HelpFile
'    lNavErrCtx = Err.HelpContext

   '/ARS-Task39 Horizon/
        Dim lngErrorNumber As Long
        Dim strError As String
    
        lngErrorNumber = Err.Number
        strError = Err.Description
        
        If lngErrorNumber = 5 Then
            'strError = "There was a problem when exporting data, you may need to change selected encoding to UTF-16."
            
            strError = "Data Export Terminated – Please change encoding to utf-16 and export again"
            Err.Raise lngErrorNumber, "modImpExp.CopyRelatedTables()", strError '//ARS-Task39b
        End If

    LogError Err.Number, strError, "modImpExp.CopyRelatedTables()"
   '/ARS-Task39 Horizon/
   
    ReleaseObject rsData
    ReleaseObject rs
'    If iLevel = 0 Then
'        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
'    End If
    Resume exit_sub
   Resume
End Sub


Public Sub CopyLWD_MudDataTables(ByVal RefColVal As String)
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sTable As String
Dim lVar As Long
Dim sFieldName As String
Dim sField As String
Dim sLookupVal As String

On Error GoTo err_handler

   DoEvents
   sSQL = "SELECT * FROM MUD_DATA WHERE MudData_ID=" & SqlChar(RefColVal)
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State <> adStateClosed Then
      
      sTable = "MUD_DATA"
      
      oTS.WriteLine "<" & sTable & ">"
      
      Do While Not rs.EOF
      'If Not rs.EOF Then
         
         'sPlatformID = rs.Fields(0).Value
         
         'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
         oTS.Write "<ROW "
         
         For lVar = 0 To rs.Fields.Count - 1
         
            If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
               sFieldName = rs.Fields(lVar).Name
               If sFieldName <> "rowguid" Then
                  If Not IsNull(rs.Fields(lVar).Value) Then
                     sField = rs.Fields(lVar).Value
                     If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                        oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                     ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                        oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                     Else
                        oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                        
                        'Don't bother with Lookup translation or UOM conversion
'                        If NeedsUOM(sTable, sFieldName) Then
'                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
'                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
'                        Else
'                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
'                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
'                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                              Else
'                                 oTS.Write " " & sLookupVal
'                              End If
'                           End If
'                        End If
                     End If
                  End If
               End If
            End If
         Next
      
         'oTS.Write ">"
         'oTS.WriteLine ""
         oTS.WriteLine ">"

         nExportedDataRows = nExportedDataRows + 1

         'oTS.WriteLine "</" & sTable & "_ROW>"
         oTS.WriteLine "</ROW>"
         
         rs.MoveNext

      'End If
      Loop
      
      oTS.WriteLine "</" & sTable & ">"

   End If

exit_sub:
    ReleaseObject rs
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, "modImpExp.CopyRelatedTables()"
    ReleaseObject rs
'    If iLevel = 0 Then
'        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
'    End If
    Resume exit_sub

Resume
End Sub



Public Sub ExportMLData(ByVal bGasTable As Boolean)
Dim sSQL As String
Dim lVar As Long
Dim strTableName As String

   If bGasTable Then
      strTableName = "tblMLGasData"
   Else
      strTableName = "tblMLData"
   End If
   
   frmExport.lblProcess.Caption = "Exporting [" & strTableName & "]"
   DoEvents
   
   
   sSQL = "SELECT " & strTableName & ".* FROM " & strTableName
   sSQL = sSQL & " INNER JOIN tblSideTrack ON " & strTableName & ".HoleID = tblSideTrack.HoleID"
   sSQL = sSQL & " WHERE tblSideTrack.WellID = " & SqlChar(WellID)
   
   nExportedDataRows = nExportedDataRows + ExportTheTable(strTableName, sSQL)

End Sub


Private Function TranslateMapping(ByVal sTbl As String, ByVal sFld As String, ByRef sTranslatedValue As Variant) As Boolean
Dim bIsMatch As Boolean

   On Error GoTo err_handler
   
   'Translation for LU_Discuss ID
   Select Case sTbl
      Case "Discuss"
         If sFld = "DisTypeID" Then
            bIsMatch = True
            sTranslatedValue = colDiscussXLate(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LU_ContractorTypeLink"
         If sFld = "ContractorTypeID" Then
            bIsMatch = True
            sTranslatedValue = colContractorTypes(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "ContractorID" Then
            bIsMatch = True
            sTranslatedValue = colMasterContractors(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "Well_Table"
         If sFld = "StatusID" Or sFld = "PurposeID" Then
            bIsMatch = True
            sTranslatedValue = colWellClassification(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "ContractorTypeLinkID" Then
            bIsMatch = True
            sTranslatedValue = colContractorTypeLink(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "WEAuto" Then
            bIsMatch = True
            sTranslatedValue = colWellElevations(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "tblSideTrack"
         If sFld = "StatusID" Or sFld = "PurposeID" Or sFld = "HoleTypeID" Then
            bIsMatch = True
            sTranslatedValue = colWellClassification(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "Gas_Table"
         If sFld = "Gas_Type" Then 'Don't xlate as not bound to ID
            'bIsMatch = True
            'sTranslatedValue = colGasTypes(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "People"
         If sFld = "ContractorID" Then
            bIsMatch = True
            sTranslatedValue = colMasterContractors(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "PositionID" Then
            bIsMatch = True
            sTranslatedValue = colPositions(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Contractors_Table"
         If sFld = "ContractorTypeLinkID" Then
            bIsMatch = True
            sTranslatedValue = colContractorTypeLink(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Well_Casing_Table"
         If sFld = "Test_Type_Code" Then
            bIsMatch = True
            sTranslatedValue = colIntegrityCode(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Well_Targets_Table"
         If sFld = "GeometryTypeCode" Then
            bIsMatch = True
            sTranslatedValue = colGeometryTypes(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Well_Formation_Tops_Table"
         If sFld = "BasinID" Then
            bIsMatch = True
            sTranslatedValue = colBasins(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "FormationID" Then
            Dim strFID As String
            Dim strFID2 As String
            Dim strOrig As String
            bIsMatch = True
            On Error Resume Next
            
            'Copy the original value
            strOrig = sTranslatedValue
            
            'Ignore the BasinID
            If InStr(1, sTranslatedValue, "{Bas}") > 0 Then
               sTranslatedValue = Left$(sTranslatedValue, InStr(1, sTranslatedValue, "{Bas}") - 1)
            End If
            
            'Get translation (if any)
            strFID = colFormations(CStr(strOrig)).TranslateID
            strFID2 = colFormations(CStr(sTranslatedValue)).TranslateID
            
            'Assign the translation (if any) which will either be the same value or a different one.
            'If there is a different value then this will be the real translation.
            If strOrig <> strFID And strFID <> "" Then
                sTranslatedValue = strFID
            Else
                If strOrig <> strFID2 And strFID2 <> "" Then sTranslatedValue = strFID2
            End If
            
            'Ignore the BasinID
            If InStr(1, sTranslatedValue, "{Bas}") > 0 Then
               sTranslatedValue = Left$(sTranslatedValue, InStr(1, sTranslatedValue, "{Bas}") - 1)
            End If
         End If
      
      Case "Lessons_Learnt"
         If sFld = "LLCatMinorID" Then
            bIsMatch = True
            sTranslatedValue = colCatMinor(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Linked_Docs"
         If sFld = "CatMinorID" Then
            bIsMatch = True
            sTranslatedValue = colDocCatMinor(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Dir_Survey_Hdr"
         If sFld = "Survey_Type_ID" Then
            bIsMatch = True
            If Not (colSrvyTypes.Count = 0) Then
                 sTranslatedValue = colSrvyTypes(CStr(sTranslatedValue)).TranslateID
            End If
         ElseIf sFld = "Service_Company_ID" Then
            bIsMatch = True
            sTranslatedValue = colMasterContractors(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Dir_Survey_Station"
         If sFld = "Survey_Type_ID" Then
            bIsMatch = True
            sTranslatedValue = colSrvyTypes(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Wireline_Header_Table"
         If sFld = "ContractorTypeLinkID" Then
            bIsMatch = True
            sTranslatedValue = colContractorTypeLink(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "tblWLGSamples", "tblWLHCSamples", "tblWLWSamples"
         If sFld = "Sample_type" Or sFld = "Sample_Type" Then
            bIsMatch = True
            sTranslatedValue = colWLSTCodes(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "Wireline_Ops_Table"
         If sFld = "WEAuto" Then
            bIsMatch = True
            sTranslatedValue = colWirelineEventCodes(CStr(sTranslatedValue)).TranslateID
         End If
            
      Case "LWD_HEADER"
         If sFld = "ServiceCo_ID" Then
            bIsMatch = True
            sTranslatedValue = colMasterContractors(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LWD_TELEMETRY"
         If sFld = "TelemetryType_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDTelemetryTypes(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LWD_OPS"
         If sFld = "Class_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDClass(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "SubClass_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDSubClass(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LWD_TOOLS"
         If sFld = "LU_Tool_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDToolSpec(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LWD_DATA_ACQUISITION"
         If sFld = "Data_Quality" Then
            bIsMatch = True
            sTranslatedValue = colLWDDataQuality(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "Cuttings_Lithology_Table"
         If sFld = "Lithology" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "Lithology_Qualifier" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "Core_Header_Table"
         If sFld = "ContractorTypeLinkID" Then
            bIsMatch = True
            sTranslatedValue = colContractorTypeLink(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "Core_Descriptions_Table"
         If sFld = "Lithology" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "Lithology_Qualifier" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "tblMCoreDescriptions"
         If sFld = "Lithology" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "Lithology_Qualifier" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         End If
      
      Case "SWC_Descriptions_Table"
         If sFld = "Lithology" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "Lithology_Qualifier" Then
            bIsMatch = True
            sTranslatedValue = colLithoDictionary(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LU_Cat_Main"
         If sFld = "CatID" Then
            bIsMatch = True
            sTranslatedValue = colCatPrimary(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_Cat_Minor"
         If sFld = "CatID" Then
            bIsMatch = True
            sTranslatedValue = colCatPrimary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "CatMainID" Then
            bIsMatch = True
            sTranslatedValue = colCatMain(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_Formations"
         If sFld = "BasinID" Then
            bIsMatch = True
            sTranslatedValue = colBasins(CStr(sTranslatedValue)).TranslateID
         End If
   
      Case "LU_Doc_Cat_Main"
         If sFld = "CatID" Then
            bIsMatch = True
            sTranslatedValue = colDocCatPrimary(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_Doc_Cat_Minor"
         If sFld = "CatID" Then
            bIsMatch = True
            sTranslatedValue = colDocCatPrimary(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "CatMainID" Then
            bIsMatch = True
            sTranslatedValue = colDocCatMain(CStr(sTranslatedValue)).TranslateID
         End If
      Case "Wireline_Event_Codes"
         If sFld = "LCAuto" Then
            bIsMatch = True
            sTranslatedValue = colWirelineLogCodes(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_Litho_Dictionary"
         If sFld = "Litho_Type_Id" Then
            bIsMatch = True
            sTranslatedValue = colLithoTypes(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_LWD_SUBCLASS"
         If sFld = "Class_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDClass(CStr(sTranslatedValue)).TranslateID
         End If
      Case "LU_LWD_TOOL_SPECS"
         If sFld = "ToolMeasType_ID" Then
            bIsMatch = True
            sTranslatedValue = colLWDToolMeasTypes(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "ServiceCo_ID" Then
            bIsMatch = True
            sTranslatedValue = colMasterContractors(CStr(sTranslatedValue)).TranslateID
         ElseIf sFld = "ToolMnemonic_Id" Then
            bIsMatch = True
            sTranslatedValue = colLWDToolMnemonics(CStr(sTranslatedValue)).TranslateID
         End If
        
  
   End Select
            
   On Error GoTo 0
   
exit_function:
   TranslateMapping = bIsMatch
   Exit Function
   
err_handler:
   If Err.Number = 5 Then
      'Invalid procedure call or argument (value not contained in collection)
      'This is expected as value will not be translated (MM)
      '
      'Additional Notes: The way Mike has structured this, if a translation doesn't exist
      'then the error that occurs as a result of attempting to access a non-existant
      'entry in the collection is handled here. (RF)
      Resume exit_function
   End If
   Resume exit_function
Resume
End Function


Private Function GetDataSourceID(ByVal sDefault_ID As String) As String
Dim sRetVal As String
Dim rs As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler

   sRetVal = sDefault_ID
   
   sSQL = "SELECT DataSourceID FROM tblDataSource"
   Set rs = New ADODB.Recordset
   'RWEB_Open
   rs.Open sSQL, cnImp
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sRetVal = rs.Fields(0).Value
         End If
      End If
   End If
   
exit_function:
   ReleaseObject rs
   GetDataSourceID = sRetVal
   Exit Function
   
err_handler:
   Resume exit_function
Resume
   
End Function


'==========================================================================
'CreateNewMaxIntID
'Desc: ???
'This function is supposed to return a unique integer value based on the
'number of rows in a given column. Unfortunately there are no checks to
'see if the correct datatype is being used and this function returns 0
'when a GUID is required/expected for instance. (RF)
'Created by: Mike McPheat
'==========================================================================
Private Function CreateNewMaxIntID(ByVal sTable As String, ByVal sColumn As String) As Variant
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lNewIntKey As Long

   On Error GoTo err_handler

   sSQL = "SELECT MAX(" & sColumn & ") FROM " & sTable
   Set rs = New ADODB.Recordset
   'RWEB_Open
   rs.Open sSQL, cnImp
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            lNewIntKey = rs.Fields(0).Value
         End If
      End If
   End If
   
   lNewIntKey = lNewIntKey + 1
   
exit_function:
   ReleaseObject rs
   CreateNewMaxIntID = lNewIntKey
   Exit Function
   
err_handler:
   Resume exit_function
Resume
   
End Function


'==========================================================================
'SetIdentity
'Desc: If this is not the GeometryTypes table then set IDENTITY_INSERT on.
'IDENTITY_INSERT can only be set on for one table at a time so it
'must be turned off again when finished.
'==========================================================================
Private Function SetIdentity(ByVal strTableName As String, ByVal strOnOff As String) As Boolean
Dim strSQL As String
Dim blnSuccess As Boolean
    
    'Make sure the table has an IDENTITY column before attempting to SET it
    If Not DoesTableHaveIdentity(strTableName) Then
        'No IDENTITY so return False
        blnSuccess = False
    Else
        strSQL = "SET IDENTITY_INSERT " & strTableName & " " & strOnOff
        
        On Error Resume Next
        cnImp.Execute strSQL
        If Err.Number <> 0 Then
            'An error occurred
           blnSuccess = False
        Else
            'Successfully SET table
            blnSuccess = True
            If UCase(strOnOff) = "ON" Then
                'Remember which table has the identity
                strIdentityHolder = strTableName
            Else
                'Successfully turned off identity so no table has it
                strIdentityHolder = ""
            End If
        End If
    End If
    
    'Return result
    SetIdentity = blnSuccess
End Function



'==========================================================================
'DoesTableHaveIdentity
'Desc: Check SQL Server to see if this table has an IDENTITY column.
'==========================================================================
Private Function DoesTableHaveIdentity(ByVal strTableName As String) As Boolean
Dim strSQL As String
Dim strResult As String
Dim objRS As ADODB.Recordset
Dim blnSuccess As Boolean
On Error GoTo exit_function

    'Initialize the result
    blnSuccess = False

    'Set our SQL query for testing for IDENTITY column. This uses built-in Microsoft SQL Server functions.
    strSQL = "SELECT OBJECTPROPERTY(OBJECT_ID('" & strTableName & "'),'TableHasIdentity')"

    'Create a new instance of our recordset object
    Set objRS = New ADODB.Recordset
    
    'Connect to R-WEB database and execute our query
    RWEB_Open
    objRS.Open strSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set objRS.ActiveConnection = Nothing
    RWEB_Close
   
    'Check if the recordset is available (open)
    If objRS.State = adStateOpen Then
        If Not objRS.EOF Then
            'Get the result
            strResult = objRS.GetString(, 1)
            
            'We just want the first character
            strResult = Left(strResult, 1)
            
            'Test result. 1=True and 0=False
            If strResult = "1" Then blnSuccess = True
        End If
    End If
    
exit_function:
    DoesTableHaveIdentity = blnSuccess
End Function


'==========================================================================
'ParseLookups
'Desc:
'==========================================================================
Private Function ParseLookups(ByVal strTableName As String, ByVal strColName As String, _
ByRef varNodeValue As Variant, ByRef ChildRow As IXMLDOMElement) As Boolean
Dim blnSuccess As Boolean
Dim blnAddLU As Boolean
Dim strMsg As String
    'Debug.Print "Table name: " & strTableName & " ... ColName: " & strColName & " " & ChildRow.nodeName
    'initialize as successful unless an error is encountered
    blnSuccess = True
    
    'Don't set flag to add lookup unless explicitly set
    blnAddLU = False
    
    'Compare table name to our list
    Select Case strTableName
    Case "LU_LithoType": If strColName = "Litho_Type_Id" Then blnAddLU = True
    Case "LU_Litho_Dictionary": If strColName = "Litho_Id" Then blnAddLU = True
    Case "LU_Discuss": If strColName = "DisTypeID" Then blnAddLU = True
    Case "LU_MasterContractors": If strColName = "ContractorID" Then blnAddLU = True
    Case "LU_ContractorTypes": If strColName = "ContractorTypeID" Then blnAddLU = True
    Case "LU_ContractorTypeLink": If strColName = "ContractorTypeLinkID" Then blnAddLU = True
    Case "LU_Well_Classification": If strColName = "WellClassID" Then blnAddLU = True
    Case "LU_Well_Elevations": If strColName = "WEAuto" Then blnAddLU = True
    Case "Gas_Types": If strColName = "GTAuto" Then blnAddLU = True
    Case "LU_Positions": If strColName = "PositionID" Then blnAddLU = True
    Case "LU_IntegrityCodeTable": If strColName = "Test_Type_Code" Then blnAddLU = True
    Case "GeometryTypes": If strColName = "GeometryTypeID" Then blnAddLU = True
    Case "LU_Cat_Primary": If strColName = "CatID" Then blnAddLU = True
    Case "LU_Cat_Main": If strColName = "CatMainID" Then blnAddLU = True
    Case "LU_Cat_Minor": If strColName = "CatMinorID" Then blnAddLU = True
    Case "LU_Basins": If strColName = "BasinID" Then blnAddLU = True
    Case "LU_Formations": If strColName = "FormationID" Then blnAddLU = True
    Case "LU_Doc_Cat_Primary": If strColName = "CatID" Then blnAddLU = True
    Case "LU_Doc_Cat_Main": If strColName = "CatMainID" Then blnAddLU = True
    Case "LU_Doc_Cat_Minor": If strColName = "CatMinorID" Then blnAddLU = True
    Case "LU_Srvy_Types": If strColName = "Survey_Type_ID" Then blnAddLU = True
    Case "tblWLSTCodes": If strColName = "STAuto" Then blnAddLU = True
    Case "Wireline_Log_Codes": If strColName = "LCAuto" Then blnAddLU = True
    Case "Wireline_Event_Codes": If strColName = "WEAuto" Then blnAddLU = True
    Case "LU_LWD_CLASS": If strColName = "Class_ID" Then blnAddLU = True
    Case "LU_LWD_DATAQUALITY": If strColName = "Data_Quality_Id" Then blnAddLU = True
    Case "LU_LWD_SUBCLASS": If strColName = "SubClass_ID" Then blnAddLU = True
    Case "LU_LWD_TELEMETRYTYPES": If strColName = "TelemetryType_ID" Then blnAddLU = True
    Case "LU_LWD_TOOL_MEASTYPES": If strColName = "ToolMeasType_ID" Then blnAddLU = True
    Case "LU_LWD_TOOL_MNEMONICS": If strColName = "ToolMnemonic_ID" Then blnAddLU = True
    Case "LU_LWD_TOOL_SPECS": If strColName = "ToolSpec_ID" Then blnAddLU = True
    Case "ShortCut_Table": If strColName = "SCID" Then blnAddLU = True
    Case Else
        'The table name is not handled so log it and report it to the user but continue parsing
        'the other rows.
        strMsg = "Unknown insertion strategy for '" & strTableName & "'"
        
        'Only show message box once per table otherwise seemingly endless loops can occur with
        'the user having to click OK button thousands of times.
        Dim intCount As Integer
        Dim blnShowMessage As Boolean
        blnShowMessage = True
        For intCount = 1 To colUnexpectedTables.Count
            If colUnexpectedTables.Item(intCount) = strTableName Then
                'Set flag to not show message box
                blnShowMessage = False
                
                'Condition met so stop looping
                intCount = colUnexpectedTables.Count + 1
            End If
        Next
        
        If blnShowMessage Then
            'Show the message box
            MsgBox strMsg, vbInformation, "Unexpected Table"
            
            'Prevent this table from producing identical message boxes
            colUnexpectedTables.Add strTableName, strTableName
        End If
        
        modLogFile.AddToErrorLog strMsg
        nErrors = nErrors + 1
        blnSuccess = False
    End Select
    
    'Actually add the lookup to the collection
    If blnAddLU Then
        AddThisLookup strTableName, strColName, varNodeValue, ChildRow
    End If
    
    'Return result
    ParseLookups = blnSuccess
End Function


'==========================================================================
'IsGuid
'Desc: Determines if the value is a GUID or not.
'Created by: Uwe Mayer
'Creation date: 2/28/2006
'Accessed: http://www.vbcode.com/Asp/showsn.asp?theID=12277
'==========================================================================
Public Function IsGuid(Guid As Variant) As Boolean
    Dim strGuid As String
    Dim strMask As String
    Dim lngIndex As Long
    Dim blnResult As Boolean
    
    blnResult = True
    If IsNull(Guid) Then
        blnResult = False
    Else
        strMask = "{[0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F]" & _
                    "-[0-9A-F][0-9A-F][0-9A-F][0-9A-F]" & _
                    "-[0-9A-F][0-9A-F][0-9A-F][0-9A-F]" & _
                    "-[0-9A-F][0-9A-F][0-9A-F][0-9A-F]" & _
                    "-[0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F]}"
        
        strGuid = CStr(Guid)
        If Left(strGuid, 6) = "{guid " And Right(strGuid, 1) = "}" Then
            strGuid = Mid(strGuid, 7, Len(strGuid) - 7)
        End If
        If Not strGuid Like strMask Then
            blnResult = False
        End If
    End If
    IsGuid = blnResult
End Function

'==========================================================================
'AddThisLookup
'Desc: Add lookup to collection
'==========================================================================
Private Sub AddThisLookup(ByVal strTableName As String, ByVal strColName As String, ByRef varNodeValue As Variant, ByRef ChildRow As IXMLDOMElement)
Dim oldvarNodeValue As Variant
    oldvarNodeValue = varNodeValue
    If IsGuid(varNodeValue) Then
        '20090107: Commented due the report importing bug in MEO when using discussion
        'varNodeValue = CreateGUID
    Else
        'if the datatype is an integer this will work
        varNodeValue = CreateNewMaxIntID(strTableName, strColName)
    End If
    
    Set oXLateData = New CTranslateParams
    oXLateData.ObsoleteID = oldvarNodeValue
    oXLateData.TranslateID = varNodeValue
    If sTranslateFromAttribute <> "" Then
        oXLateData.TranslateName = DecodeXML(ChildRow.getAttribute(sTranslateFromAttribute))
        On Error Resume Next
        colWorkingXLate.Add oXLateData, oldvarNodeValue
        If Err.Number <> 0 Then
           If Err = 457 Then 'This key is already associated with an element of this collection
              colWorkingXLate(oldvarNodeValue).TranslateID = oXLateData.TranslateID
              colWorkingXLate(oldvarNodeValue).TranslateName = oXLateData.TranslateName
           End If
        End If
        If modMain.DEBUG_ON Then modLogFile.AddToInsertLog "Adding Lookup for " & strTableName & ": '" & oXLateData.TranslateName & "'"
    Else
        'There is no correct translation so leave the XML value alone
        varNodeValue = oldvarNodeValue
    End If
    
End Sub


'==========================================================================
'GetNonLU_SQL
'Desc: Get a SQL string that can be used to .
'==========================================================================
Private Function GetNonLU_SQL(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal colPKeys As Collection, ByRef strXMLKeyColVal As String) As String
Dim strWhere As String
Dim strSQL As String
Dim intCounter As Integer

        'Initialize the SQL strings
        strSQL = ""
        strWhere = ""
        
        'Create a SQL string
        If colPKeys.Count > 0 Then
            strSQL = "SELECT * FROM " & strTableName
            
            For intCounter = 1 To colPKeys.Count
                strKeyColName = colPKeys(intCounter)
                strXMLKeyColVal = ""
                strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
                
                If strWhere = "" Then
                    strWhere = " WHERE " & strKeyColName & "= '" & strXMLKeyColVal & "'"
                Else
                    strWhere = strWhere & " AND " & strKeyColName & "= '" & strXMLKeyColVal & "'"
                End If
            Next
            
            'Build complete SQL
            strSQL = strSQL & strWhere
        End If
        
        'Return result
        GetNonLU_SQL = strSQL
End Function



'==========================================================================
'GetTheXMLKeyColVal
'Desc: Get the XML key column value and return it as a string. This is
'handled differently depending on whether it is a lookup or not.
'Also set the XMLKeyColName in some cases so this is a referenced parameter.
'==========================================================================
Private Function GetTheXMLKeyColVal(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByRef strKeyColName As String, ByVal colPKeys As Collection) As String
Dim strXMLKeyColVal As String
Dim strErrorMsg As String
On Error GoTo err_handler

    'Initialize our return variable
    strXMLKeyColVal = ""
    
    'Determine if there is one primary key or multiple primary keys
    If colPKeys.Count = 1 Then
        'For most cases, simply accept the primary key column.
        Select Case strTableName
        Case "LU_Litho_Dictionary"
            strKeyColName = "Long_Desc"
            strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
        Case Else
            strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
        End Select
    Else
        Select Case strTableName
            'This section has been simplified greatly by merely naming the column name
            'that is wanted from the multi-primary key tables (RF)
            Case "LU_IntegrityCodeTable"
               strKeyColName = "Test_Type_Code"
               strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
            Case "GeometryTypes"
                strKeyColName = "GeometryTypeCode"
                strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
            Case "LU_Basins"
                strKeyColName = "BasinID"
                strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
            Case "LU_Formations"
                strKeyColName = "FormationID"
                strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
            Case "LU_LithoType"
                strKeyColName = "Litho_Type_Id"
                strXMLKeyColVal = ChildRow.getAttribute(strKeyColName)
            Case Else
                'A multiple primary key table other than those expected has been encountered.
                strErrorMsg = "Unexpected multiple-column primary key in lookup table " & strTableName
                'MsgBox strErrorMsg, vbExclamation, "Error in GetTheXMLKeyColVal"
                modLogFile.AddToErrorLog strErrorMsg & "  Table: " & strTableName
                nErrors = nErrors + 1
        End Select
    End If


exit_function:
    GetTheXMLKeyColVal = strXMLKeyColVal
    Exit Function
err_handler:
    modLogFile.AddToErrorLog "Error in GetTheXMLKeyColVal. Table: " & strTableName & " Column: " & strKeyColName _
    & "   Err#: " & Err.Number & " - " & Err.Description
    nErrors = nErrors + 1
    GoTo exit_function
End Function




'==========================================================================
'LookupComparison
'Desc: Compares the destination database with the XML file for lookups.
'==========================================================================
Private Function LookupComparison(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByRef sTranslateFromAttribute As String, ByRef blnUpdate As Boolean, _
ByRef strSQL As String, ByRef sXMLKeyColVal As String, ByRef lngProgress As Long, _
ByRef objRS As ADODB.Recordset, ByVal blnUseGUIDMatch As Boolean) As Boolean
Dim blnEndRow As Boolean
Dim strTranslateID As String
Dim strBasinID As String
Dim strMsg As String
Dim strValue As String

    'Initialize the return value (don't end the row parsing by default)
    blnEndRow = False
    strTranslateID = ""
    
    If Not blnUpdate Then 'blnUpdate should always be false at this stage after being initialized
        '//////////////////////////////////////////////////////////////
        '
        '               DESTINATION DATABASE PREPARATION POINT!
        '
        'Make up the actual SQL query statement that will be used on the destination database.
        'NOTE: This section determines what value is in the destination database and it is
        'this value that is used for the comparison. VERY IMPORTANT.
        '//////////////////////////////////////////////////////////////
        
        If blnUseGUIDMatch Then
            'Make SQL based on GUIDs (primary key) - this search first
            strSQL = modMakeSQL.MakeSQLByGUID(ChildRow, strTableName, strKeyColName)
        Else
            'Make SQL based on Name field - this search second (only if needed)
            strSQL = modMakeSQL.MakeSQLByName(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute)
        End If
        
        If strSQL = "NO_SQL" Then
            blnEndRow = True
            GoTo exit_function
        End If
        
        
        'Read in the data from the destination database.
        Set objRS = New ADODB.Recordset
        If strSQL <> "" Then
            objRS.Open strSQL, cnImp, adOpenKeyset, adLockOptimistic
        Else
            Debug.Print strTableName
        End If
        
        If objRS.State <> adStateOpen Then
            blnEndRow = True
            GoTo exit_function
        Else
            'Special case for handling LU_LithoType table
            If strTableName = "LU_LithoType" And Not blnUseGUIDMatch Then
                HandleLithoTypeTable ChildRow, objRS, blnUpdate
                blnEndRow = blnUpdate
                GoTo exit_function
            End If
            
            'Special case for handling LU_Basins table
            If strTableName = "LU_Basins" And Not blnUseGUIDMatch Then
                HandleBasinsTable ChildRow, objRS, blnUpdate
                'blnEndRow = blnUpdate
                GoTo exit_function
            End If
'            If strTableName = "LU_Formations" And Not blnUseGUIDMatch Then Stop
            If Not objRS.EOF Then
                'Get the key column value from the destination DB
                strTranslateID = objRS.Fields(strKeyColName).Value
                
                '//////////////////////////////////////////////////////////////
                '
                '               COMPARISON POINT!
                '
                'Compare the value from the destination database with the value from the XML file
                '//////////////////////////////////////////////////////////////
                If (strTranslateID <> sXMLKeyColVal) Or (strTableName = "LU_Formations") Then
    
                    'Prepare special if lookup formations. This string contains the basin ID as
                    'well as the formation value.
                    If strTableName = "LU_Formations" Then
                        On Error Resume Next
                        strBasinID = ChildRow.getAttribute("BasinID")
                        strBasinID = colBasins(strBasinID)
                        On Error GoTo err_handler
                        sXMLKeyColVal = sXMLKeyColVal & "{Bas}" & strBasinID
                    End If
                    
                    'Prepare special if lookup LU_Litho_Dictionary. This string contains the
                    'Litho_Type_Id as well as the dictionary value.
'                    If strTableName = "LU_Litho_Dictionary" Then
'                        On Error Resume Next
'                        strBasinID = ChildRow.getAttribute("Litho_Type_ID")
'                        strBasinID = colBasins(strBasinID)
'                        On Error GoTo err_handler
'                        sXMLKeyColVal = sXMLKeyColVal & "{Bas}" & strBasinID
'                    End If
                    
                    'Create and populate a translation object
                    Set oXLateData = New CTranslateParams
                    oXLateData.ObsoleteID = sXMLKeyColVal
                    oXLateData.TranslateID = strTranslateID
                    If sTranslateFromAttribute <> "" Then
                        oXLateData.TranslateName = DecodeXML(ChildRow.getAttribute(sTranslateFromAttribute))
                    End If
                    
                    'Add the translation object to the collection
                    colWorkingXLate.Add oXLateData, sXMLKeyColVal
                    
                    blnUpdate = True
                Else
                    'An item exists which matches in the database and the XML so a potential update
                    '(as opposed to an insert) is in order.
                    blnUpdate = True
                End If
                  
                
            Else 'objRS.EOF IS true
                If blnUseGUIDMatch Then
                'Not strTableName = "LU_LWD_TOOL_MNEMONICS" _

                    'There is no match for the GUID comparison so now try Name comparison
                    blnEndRow = LookupComparison(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute, _
                    blnUpdate, strSQL, sXMLKeyColVal, lngProgress, objRS, False)
                Else
                    'There is no match for either GUID or Name comparisons of this lookup row
                    blnUpdate = False
                                        
                    'Log the not matched Lookup entry
                    If strTableName = "LU_ContractorTypeLink" Then
                        On Error Resume Next
                        strMsg = "Lookup not found. TABLE: " & strTableName
                        
                        'Contractor
                        strMsg = strMsg & vbCrLf & "XML Contractor: '"
                        strValue = ChildRow.getAttribute("ContractorID")
                        If strValue <> "" Then
                            strMsg = strMsg & strValue
                            strMsg = strMsg & vbCrLf & "XLate Contractor: '"
                            strMsg = strMsg & colMasterContractors(strValue).TranslateName
                            strMsg = strMsg & "'"
                        Else
                            strMsg = strMsg & "EMPTY ContractorID!'"
                        End If
                        
                        'Service
                        strMsg = strMsg & vbCrLf & "XML Service: '"
                        strValue = ChildRow.getAttribute("ContractorTypeID")
                        If strValue <> "" Then
                            strMsg = strMsg & strValue
                            strMsg = strMsg & vbCrLf & "XLate Service: '"
                            strMsg = strMsg & colContractorTypes(strValue).TranslateName
                            strMsg = strMsg & "'"
                        Else
                            strMsg = strMsg & "EMPTY ContractorTypeID!'"
                        End If
                        strMsg = strMsg & vbCrLf & strSQL & vbCrLf
                        If modMain.DEBUG_ON Then
                            modLogFile.AddToErrorLog strMsg
                            nErrors = nErrors + 1
                        End If
                        On Error GoTo err_handler
                    Else
                        'User feedback for logs
                        strMsg = "Lookup not found for " & strTableName
                        If Not (sTranslateFromAttribute = "") Then
                            strMsg = strMsg & ": '" & ChildRow.getAttribute(sTranslateFromAttribute) & "'"
                        End If
                        
                        If modMain.DEBUG_ON Then
                            modLogFile.AddToErrorLog strMsg
                            nErrors = nErrors + 1
                        End If
                    End If
                    
                    'For now add empty ID for LU_MasterContractors & LU_Contractors
                    'so we can build LU_ContractorTypeLink - if not empty
                    If strTableName = "LU_MasterContractors" Or strTableName = "LU_ContractorTypes" Then
                        'Create translation object
                        Set oXLateData = New CTranslateParams
                        oXLateData.ObsoleteID = sXMLKeyColVal
                        oXLateData.TranslateID = ""
                        
                        'Add to the appropriate collection
                        Select Case strTableName
                        Case "LU_MasterContractors": colMasterContractors.Add oXLateData, sXMLKeyColVal
                        Case "LU_ContractorTypes": colContractorTypes.Add oXLateData, sXMLKeyColVal
                        End Select
                    End If
                End If
            End If
        End If
    End If
    
exit_function:
    'Return true if it requires the parsing of the row to end
    LookupComparison = blnEndRow
    Exit Function
err_handler:
    modLogFile.AddToErrorLog "Error in LookupComparison. Table: " & strTableName & " Column: " & strKeyColName _
    & "   Err#: " & Err.Number & " - " & Err.Description
    nErrors = nErrors + 1
    GoTo exit_function
End Function


'==========================================================================
'HandleLithoTypeTable
'Desc: Special case for handling LU_LithoType table.
'Created by: Rob Francis
'Creation date: 10 May 2006
'==========================================================================
Private Sub HandleLithoTypeTable(ByRef ChildRow As IXMLDOMElement, ByRef objRS As ADODB.Recordset, ByRef blnUpdate As Boolean)
Dim strDBValue As String
Dim strXMLValue As String
Dim strSQL As String

    'Get the XML value for LithoType_Id
    strXMLValue = ChildRow.getAttribute("Litho_Type_Id")
    
    If Not objRS.EOF Then
        '---------------- ENTRY EXISTS BUT DON'T UPDATE ---------------
        
        'Get the DB value for LithoType_Id
        strDBValue = CStr(objRS.Fields("Litho_Type_Id").Value)
        
        'Make SQL query based on Litho_Type_Id field
        strSQL = modMakeSQL.MakeSQLByName(ChildRow, "LU_LithoType2", "Litho_Type_Id", sTranslateFromAttribute)
        objRS.Close
        Set objRS = New ADODB.Recordset
        If strSQL <> "" Then objRS.Open strSQL, cnImp, adOpenKeyset, adLockOptimistic
        
        'Check for a match of Litho_Type_Id
        If objRS.State <> adStateOpen Then
            If objRS.EOF Then
                'The LithoType Name is a match but not the LithoType_ID so just add to our
                'translation collection.
                modLUCollections.AddExistingTranslation "LU_LithoType", strXMLValue, strDBValue, ChildRow
            End If
        End If

        blnUpdate = True
    Else
        '----------------------- INSERTING ---------------------------
        
        'Make SQL query based on Litho_Type_Id field
        strSQL = modMakeSQL.MakeSQLByName(ChildRow, "LU_LithoType2", "Litho_Type_Id", sTranslateFromAttribute)
        objRS.Close
        Set objRS = New ADODB.Recordset
        If strSQL <> "" Then objRS.Open strSQL, cnImp, adOpenKeyset, adLockOptimistic
        
        'Check for a match of Litho_Type_Id
        If objRS.State = adStateOpen Then
            If objRS.EOF Then
                'The LithoType Name is new (no match) AND the LithoType_ID does not exist so just insert
                blnUpdate = False
            Else
                'The LithoType Name is new (no match) BUT the LithoType_ID already exists for another entry
                'so create a new ID before inserting and add it to the translation collection.
                
                'First get new id value
                strDBValue = CStr(CreateNewMaxIntID("LU_LithoType", "Litho_Type_Id"))
                
                'Add to the translation collection
                modLUCollections.AddExistingTranslation "LU_LithoType", strXMLValue, strDBValue, ChildRow
                
                'Flag as insert
                blnUpdate = False
            End If
        Else
            'Flag as insert
            blnUpdate = False
        End If
        
    End If
End Sub


'==========================================================================
'HandleBasinsTable
'Desc: Special case for handling LU_Basins table.
'Created by: Rob Francis
'Creation date: 11 May 2006
'==========================================================================
Private Sub HandleBasinsTable(ByRef ChildRow As IXMLDOMElement, ByRef objRS As ADODB.Recordset, ByRef blnUpdate As Boolean)
Dim strDBValue As String
Dim strXMLValue As String
Dim strSQL As String
Dim objRSTemp As ADODB.Recordset

    'Get the XML value for BasinID
    strXMLValue = ChildRow.getAttribute("BasinID")
 '   If ChildRow.getAttribute("Basin_Name") = "Green Basin" Then Stop
    If Not objRS.EOF Then
        '---------------- ENTRY EXISTS ---------------
        
        'Get the DB value for BasinID
        strDBValue = CStr(objRS.Fields("BasinID").Value)
        
        'If different then add to our translation collection.
        If strDBValue <> strXMLValue Then
            modLUCollections.AddExistingTranslation "LU_Basins", strXMLValue, strDBValue, ChildRow
        End If
        
        'Make SQL query based on BasinID field
        strSQL = modMakeSQL.MakeSQLByName(ChildRow, "LU_Basins2", "BasinID", sTranslateFromAttribute)
        Set objRSTemp = New ADODB.Recordset
        If strSQL <> "" Then objRSTemp.Open strSQL, cnImp, adOpenKeyset, adLockOptimistic
        
        'Check for a match of BasinID
        If objRSTemp.State = adStateOpen Then
            If objRSTemp.EOF Then
                'The Basin_Name is a match but not the BasinID
                
                'Flag that we don't want inserts made
                blnBasinNameMatch = True
            End If
        End If

        blnUpdate = True
    Else
        '----------------------- NO BASIN NAME MATCH ---------------------------
        
        'Make SQL query based on BasinID field
        strSQL = modMakeSQL.MakeSQLByName(ChildRow, "LU_Basins2", "BasinID", sTranslateFromAttribute)
        objRS.Close
        Set objRS = New ADODB.Recordset
        If strSQL <> "" Then objRS.Open strSQL, cnImp, adOpenKeyset, adLockOptimistic
        
        'Check for a match of BasinID
        If objRS.State = adStateOpen Then
            If objRS.EOF Then
                'The Basin_Name is new (no match) AND the BasinID does not exist so just insert
                blnUpdate = False
            Else
                'The Basin_Name is new (no match) BUT the BasinID already exists for another entry
                'so check if user wants to update (or insert).
                
                'Flag as update
                blnUpdate = True
            End If
        Else
            'Flag as insert
            blnUpdate = False
        End If
        
    End If
End Sub



'==========================================================================
'InsertNewItem
'Desc: Attempts to insert a row of data into the destination database. All
'errors are logged.
'Created by: Mike McPheat
'Modified by: Rob Francis
'Modification date: 12 April 2006
'Modifications:
' * Moved code into this subroutine.
' * Added appropriate parameters and local variables.
' * Commented code and cleaned up the overall layout.
'==========================================================================
Private Sub InsertNewItem(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal strColumnList As String, ByVal strColumnValList As String, _
ByVal lngRows As Long, ByVal blnFirstTime As Boolean, ByVal strBestHumanID As String)
Dim strSQL As String
Dim blnWriteGenericError As Boolean
Dim strErrMsg As String
Dim lngErrNum As Long

    'Prepare the SQL statement
    strSQL = strSQL & "INSERT INTO " & strTableName
    strSQL = strSQL & " (" & strColumnList & ") "
    strSQL = strSQL & " VALUES( " & strColumnValList & ")"
    
    If modMain.DEBUG_ON Then modLogFile.AddToInsertLog "Attempting to insert following SQL:  " & strSQL
    
    'Execute the SQL statement
    On Error Resume Next
    cnImp.Execute strSQL
    
    'AS-20140623
    If DEBUG_ON Then
      AddToErrorLog "modImpExp.InsertNewItem: " & cnImp.Properties("Initial Catalog")
    End If
    
    'Handle any errors that may have occurred as a result of executing our SQL statement
    If Err.Number <> 0 Then
        ' ## Assign the error number and message to variables.
        strErrMsg = Err.Description
        lngErrNum = Err.Number
        
        'Look for Primary Key/Foreign Key conflict error (same GUID being inserted twice)
        If lngErrNum = -2147217873 Then
            'Prevent getting stuck in an infinite loop
            If blnFirstTime Then
                Select Case strTableName
                Case "LWD_HEADER": ReAttemptLWDHeader objTableNode, strTableName, strSQL, lngRows
                Case "Core_Header_Table": ReAttemptCoreHeader objTableNode, strTableName, strSQL, lngRows, strErrMsg
                Case "LU_MasterContractors"
                    ReAttemptGeneric objTableNode, strTableName, strKeyColName, strColumnList, strColumnValList, lngRows, strBestHumanID
                Case "Well_Table"
                    modLogFile.AddToErrorLog "[InsertNewItem] " & lngErrNum & ": " & strErrMsg
                    modLogFile.AddToErrorLog strSQL
                    nErrors = nErrors + 1
                Case Else
                    blnWriteGenericError = True
                End Select
            Else
                blnWriteGenericError = True
            End If
        Else
            blnWriteGenericError = True
        End If
        
        'Write the error message to log file
        If blnWriteGenericError And modMain.DEBUG_ON Then
            modLogFile.AddToErrorLog "[InsertNewItem] " & lngErrNum & ": " & strErrMsg
            modLogFile.AddToErrorLog strSQL
            nErrors = nErrors + 1
        End If
    Else
        modLogFile.AddToInsertLog "Inserted into table " & strTableName & ": '" & strBestHumanID & "'"
        nInserted = nInserted + 1
    End If
End Sub


'==========================================================================
'ReAttemptGeneric
'Desc: After failing due to a GUID conflict, this generic function will
'generate a new GUID to replace the old primary key GUID. It then calls
'the InsertNewItem function, which handles the actual insertion.
'Created by: Rob Francis
'Creation date: 13 April 2006
'==========================================================================
Private Sub ReAttemptGeneric(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal strColumnList As String, ByVal strColumnValList As String, _
ByVal lngRows As Long, ByVal strBestHumanID As String)
Dim arrColNames() As String
Dim arrColValues() As String
Dim strNewGUID As String
Dim strA As String
Dim intPosition As Integer
Dim intMaxCols As Integer

    'Get the old strings and split them into individual elements
    arrColNames = Split(strColumnList, ",")
    arrColValues = Split(strColumnValList, ",")
    
    'Create new GUID and make it SQL compliant
    strNewGUID = CreateGUID
    strNewGUID = SqlChar(strNewGUID)
    
    'Get the maximum number of columns according to the zero-based array
    intMaxCols = UBound(arrColNames)
    
    'Find the primary key
    For intPosition = 0 To intMaxCols
        If arrColNames(intPosition) = strKeyColName Then
            'Retreive the old GUID
            strA = arrColValues(intPosition)
            
            'Replace the old GUID with the new GUID
            strColumnValList = Replace(strColumnValList, strA, strNewGUID, 1, 1)
            
            'Exit the loop
            intPosition = intMaxCols
        End If
    Next
        
    'Try again with new GUID
    InsertNewItem objTableNode, strTableName, strKeyColName, strColumnList, strColumnValList, lngRows, False, strBestHumanID
End Sub


'==========================================================================
'ReAttemptLWDHeader
'Desc: Reattempts to insert a row of data into the destination database.
'Created by: Mike McPheat
'==========================================================================
Private Sub ReAttemptLWDHeader(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, _
ByVal strSQL As String, ByVal lngRows As Long)
    'Check LWD_HEADER and possibly correct insert
    If strTableName = "LWD_HEADER" Then
       modMain.cnImp.Execute "INSERT INTO MUD_DATA (MudData_ID,Hole_ID,Well_ID) VALUES (" _
       & SqlChar(objTableNode.childNodes(lngRows).Attributes(3).nodeValue) & "," _
       & SqlChar(objTableNode.childNodes(lngRows).Attributes(2).nodeValue) & "," _
       & SqlChar(objTableNode.childNodes(lngRows).Attributes(1).nodeValue) & ")"
       If Err.Number <> 0 Then
          modLogFile.AddToErrorLog Err.Number & ": " & Err.Description & " [ReAttemptLWDHeader]"
          nErrors = nErrors + 1
       Else
          'Fire off original Statement
          Err.Clear
          cnImp.Execute strSQL
          If Err.Number <> 0 Then
             modLogFile.AddToErrorLog Err.Number & ": " & Err.Description & " [ReAttemptLWDHeader]"
             nErrors = nErrors + 1
          End If
       End If
    End If
End Sub


'==========================================================================
'ReAttemptCoreHeader
'Desc: Reattempts to insert a row of data into the destination database.
'Created by: Mike McPheat
'==========================================================================
Private Sub ReAttemptCoreHeader(ByRef objTableNode As IXMLDOMNode, ByVal strTableName As String, _
ByVal strSQL As String, ByVal lngRows As Long, ByVal strErrMsg As String)
Dim strSQL2 As String
Dim lngRecordsAffected As Long

    'Check Core_Header_Table and possibly correct insert
    If strTableName = "Core_Header_Table" Then
    
        If InStr(1, strErrMsg, "LU_ContractorTypeLink", vbTextCompare) <> 0 Then
            modLogFile.AddToErrorLog Err.Number & ": " & strErrMsg & " [ReAttemptCoreHeader]"
            modLogFile.AddToErrorLog strSQL
            nErrors = nErrors + 1
        Else
            ' ## Examine the error message to see which field it is having trouble with.
            ' ## Possible foreign key conflicts:
            ' ## "table 'Well_Formation_Tops_Table', column 'FTAuto'"
            ' ## "table 'tblSideTrack', column 'HoleID'"
            ' ## "table 'tblSideTrack', column 'UserSetID'"
            
            If InStr(strErrMsg, "table 'Well_Formation_Tops_Table', column 'FTAuto'") Then
                strSQL2 = "INSERT INTO Well_Formation_Tops_Table (FTAuto,HoleID,UserSetID) VALUES (" & SqlChar(objTableNode.childNodes(lngRows).Attributes(2).nodeValue) & "," & SqlChar(objTableNode.childNodes(lngRows).Attributes(1).nodeValue) & ",1)"
                cnImp.Execute strSQL2, lngRecordsAffected
            End If
            
            
            'Fire off original Statement
            Err.Clear
            cnImp.Execute strSQL
            If Err.Number <> 0 Then
               modLogFile.AddToErrorLog Err.Number & ": " & Err.Description & " [ReAttemptCoreHeader]"
               nErrors = nErrors + 1
            End If
            
        End If
    End If
End Sub


'==========================================================================
'PrepareToUpdateRow
'Desc: Before assigning the value to be updated, check that the new node
'value complies with the expected data type.
'
'Note: The IsNull condition means that varNodeValue is not checked before
'insertion to conform to required data type. Also note, that the Var
'function may be rounding results plus has no error checking. Individual
'conversion functions such as CDbl and CInt may be better instead although
'these also round data. (RF)
'==========================================================================
Private Sub PrepareToUpdateRow(ByRef objRS As ADODB.Recordset, ByRef blnHasUpdate As Boolean, _
ByVal strColName As String, ByRef varNodeValue As Variant)
Dim bBoolVal As Boolean
Dim strErrorMsg As String
Dim strVal1 As String
Dim strVal2 As String
On Error GoTo ptur_err
    If IsNull(objRS.Fields(strColName).Value) Then
        objRS.Fields(strColName).Value = varNodeValue
        blnHasUpdate = True
    Else
        If CStr(objRS.Fields(strColName).Value) <> CStr(varNodeValue) Then
            If (objRS.Fields(strColName).Type = adDouble) _
            Or (objRS.Fields(strColName).Type = adInteger) _
            Or (objRS.Fields(strColName).Type = adCurrency) _
            Or (objRS.Fields(strColName).Type = adSmallInt) Then
                'Numeric field
                
                'Convert both values to strings and truncate
                strVal1 = CStr(objRS.Fields(strColName).Value)
                strVal2 = CStr(Val(varNodeValue))
                strVal1 = Left(strVal1, 15)
                strVal2 = Left(strVal2, 15)
                
                'Only change this column if there is a difference within the first
                '15 characters otherwise we end up truncating the real value unnecessarily.
                'If objRS.Fields(strColName).Value <> Val(varNodeValue) Then
                If strVal1 <> strVal2 Then
                   objRS.Fields(strColName).Value = varNodeValue
                   blnHasUpdate = True
                End If
            ElseIf objRS.Fields(strColName).Type = adDBTimeStamp Then
                'DateTime field
                If Format$(objRS.Fields(strColName).Value, "dd-Mmm-yyyy Hh:nn:ss") <> Format$(varNodeValue, "dd-Mmm-yyyy Hh:nn:ss") Then
                   objRS.Fields(strColName).Value = varNodeValue
                   blnHasUpdate = True
                End If
            ElseIf objRS.Fields(strColName).Type = adBoolean Then
                'Boolean field
                bBoolVal = False
                Select Case varNodeValue
                Case "True": bBoolVal = True
                Case "1": bBoolVal = True
                Case "-1": bBoolVal = True
                End Select

                If objRS.Fields(strColName).Value <> bBoolVal Then
                    objRS.Fields(strColName).Value = bBoolVal
                    blnHasUpdate = True
                End If
            Else
                'Other data type so don't modify.
                objRS.Fields(strColName).Value = varNodeValue
                blnHasUpdate = True
            End If
        End If
    End If 'IsNull(objRS.Fields(strColName).Value)
    
    Exit Sub
    
    'Error handler for error logging and debugging
ptur_err:
    If Not Err.Number = 3265 Then
        strErrorMsg = "Error in PrepareToUpdateRow" & vbCrLf
        strErrorMsg = strErrorMsg & "    Column Name: " & strColName
        strErrorMsg = strErrorMsg & "    Node Value: " & varNodeValue
        strErrorMsg = strErrorMsg & "    Column Name: " & strColName
        strErrorMsg = strErrorMsg & vbCrLf
        strErrorMsg = strErrorMsg & "(" & Err.Number & ") " & Err.Description
        modLogFile.AddToErrorLog strErrorMsg
        nErrors = nErrors + 1
    Else
        'Not all columns exist in both database and XML and therefore not all columns are compared.
    End If
End Sub


'==========================================================================
'PrepareToInsertRow
'Desc: This subroutine is not for inserting rows but merely to add to the
'list of additional changes occurring for this row. The subroutine should
'be called once only for each element in the row that is to be inserted.
'Created by: Rob Francis
'Creation Date: 13 April 2006
'
'TODO: can look at removing the GUID creation now...
'==========================================================================
Private Sub PrepareToInsertRow(ByVal IsLookup As Boolean, ByVal strTableName As String, _
ByVal strColName As String, ByRef strColumnList As String, ByRef strColumnValList As String, _
ByVal lngColumns As Long, ByRef varNodeValue As Variant, ByRef ChildRow As IXMLDOMElement, _
ByRef blnEndRow As Boolean)
    'Need to look into this function further
    If IsLookup Then
         'Add the lookups
         If ParseLookups(strTableName, strColName, varNodeValue, ChildRow) = False Then
            blnEndRow = True
            Exit Sub
         End If
    End If
    
    If lngColumns <> 0 Then
        strColumnList = strColumnList & "," & strColName
        
        'prepare to append to the values string
        strColumnValList = strColumnValList & ","
    Else
        strColumnList = strColName
        
        'initialize the values string
        strColumnValList = ""
    End If
    
    'Note that varNodeValue is NOT a Boolean variable but is actually
    'a Variant, so we are replacing True and False with integer values.
    If varNodeValue = "True" Then
       strColumnValList = strColumnValList & SqlChar("1")
    ElseIf varNodeValue = "False" Then
       strColumnValList = strColumnValList & SqlChar("0")
    Else
         'Avoid the SQL Server error -2147217900:
         'Syntax error converting from a character string to uniqueidentifier.
         'by testing for the columns that are of type uniqueidentifier and if
         'they are 0 then supply them with a new GUID.
         If (strTableName = "LU_Cat_Minor") Or (strTableName = "LU_Doc_Cat_Minor") Then
             'Only continue if the value is 0
             If (varNodeValue = "0") Then
                 'Only look at these 3 uniqueidentifier type columns
                 If (strColName = "CatMinorID") Or (strColName = "CatID") Or (strColName = "CatMainID") Then
                     'Assign a new GUID
                     varNodeValue = CreateGUID
                 End If
             End If
         End If
         
         
         'Add the value to the values string
         If (strTableName = "Morning_Report_Table") And (strColName = "Daily_Cost") Then
           strColumnValList = strColumnValList & varNodeValue
         ElseIf (strTableName = "Well_Table") And (strColName = "AFE_Amount") Then
           strColumnValList = strColumnValList & varNodeValue
         Else
           strColumnValList = strColumnValList & SqlChar(varNodeValue)
         End If
    End If
End Sub


'==========================================================================
'GetBestHumanID
'Desc: The primary key is not always the best for a human user reading log
'files to identify an object with. This function tries to offer a more
'friendly alternative to aid when reading log files.
'Created by: Rob Francis
'Creation Date: 26 April 2006
'==========================================================================
Private Function GetBestHumanID(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal IsLookup As Boolean, ByVal sTranslateFromAttribute As String) As String
Dim strGoodID As String
On Error GoTo exit_function
    'Initialize value
    strGoodID = ""
    
    'Check for special conditions
    Select Case strTableName
    Case "BitRunData": ChildRow.getAttribute ("BitMaker") & " " & ChildRow.getAttribute("BitType") & " " & ChildRow.getAttribute("BitName")
    Case "ShortCut_Table": strGoodID = ChildRow.getAttribute("Shortcut") & " = " & ChildRow.getAttribute("Expansion")
    Case "WLPView": strGoodID = ChildRow.getAttribute("Descr")
    Case "Well_Projects": strGoodID = ChildRow.getAttribute("Project_Name")
    Case "Well_Table": strGoodID = ChildRow.getAttribute("Well")
    Case "LU_LithoType": strGoodID = ChildRow.getAttribute("Litho_Type")
    Case "People": strGoodID = ChildRow.getAttribute("FName") & " " & ChildRow.getAttribute("SName")
    Case "Cuttings_Description_Header_Table": strGoodID = Left(ChildRow.getAttribute("Summary"), 40) & "..."
    Case "Cuttings_Lithology_Table": strGoodID = ChildRow.getAttribute("Lithology") & " " & Left(ChildRow.getAttribute("Descriptions"), 40) & "..."
    Case "Morning_Report_Table": strGoodID = Left(ChildRow.getAttribute("H24_Summary"), 40) & "..."
    Case Else:
        'Nothing specific so go with generic
        If IsLookup And Not (sTranslateFromAttribute = "") Then
            strGoodID = DecodeXML(ChildRow.getAttribute(sTranslateFromAttribute))
        Else
            strGoodID = DecodeXML(ChildRow.getAttribute(strKeyColName))
        End If
        
        'Don't return a GUID
        If IsGuid(strGoodID) Then strGoodID = " Internal Database link/value"
    End Select

exit_function:
    'Return the result
    GetBestHumanID = strGoodID
End Function

Public Sub RemoveNonExistUserIdInViewTable()
   
   'Try to get User Id for OPS
   Dim strSQL As String
   strSQL = "Select Sec_User From tblSecurity_User where Sec_Type = 'OPS'"
   
   Dim strUserId As String
   strUserId = GetString(strSQL)
   
   'If OPS can't be found just use the first one
   If strUserId = "" Then
      strSQL = "Select Top 1 Sec_User From tblSecurity_User"
      strUserId = GetString(strSQL)
      If strUserId = "" Then
         Exit Sub
      End If
   End If
   
   'Fix view with wrong user id
   strSQL = "Update WLPView Set UserID = '" + strUserId + "' Where UserID Not In (Select Sec_User From tblSecurity_User) Or UserId Is NULL"
   modMain.cnImp.Execute strSQL
   
End Sub

Private Function GetString(ByVal SQL As String)
   
   Dim adr As ADODB.Recordset
   Set adr = New ADODB.Recordset
   
   adr.CursorLocation = adUseClient
   adr.Open SQL, cnImp, adOpenStatic, adLockReadOnly
   Set adr.ActiveConnection = Nothing
   
   If adr.RecordCount = 0 Then
      GetString = ""
      GoTo CleanUp
   End If
   
   GetString = Trim$(adr(0) & "")

CleanUp:
   
   adr.Close
   Set adr = Nothing
   
End Function

Public Function FormatUnicode(ByVal sTxt As String) As String
'//ARS-Task39
Dim arrB() As Byte
Dim newTxt As String
Dim intI As Long

    arrB = sTxt
    newTxt = ""

    For intI = 0 To UBound(arrB) Step 2
'        If arrB(intI) <> 0 And arrB(intI + 1) = 0 Then  'normal char
'            newTxt = newTxt & Chr(arrB(intI))
'        ElseIf arrB(intI + 1) <> 0 Then 'unicode char
'            newTxt = newTxt & "?"     'change unicode char with *
'        Else    'chr(0) char
            newTxt = newTxt & Chr(arrB(intI))
'        End If
    Next
    FormatUnicode = newTxt
End Function


Private Function GetRelationLevelTable() As ADODB.Recordset
'AS-20141219

Dim sSQL As String

   sSQL = "create procedure #SP_GetRelatedTable As begin"
   sSQL = sSQL & " with fk_tables as ("
   sSQL = sSQL & "     select    s1.name as from_schema"
   sSQL = sSQL & " ,        o1.Name as from_table"
   sSQL = sSQL & " ,        s2.name as to_schema"
   sSQL = sSQL & " ,        o2.Name as to_table"
   sSQL = sSQL & " from    sys.foreign_keys fk"
   sSQL = sSQL & " inner    join sys.objects o1"
   sSQL = sSQL & " on        fk.parent_object_id = o1.object_id"
   sSQL = sSQL & " inner    join sys.schemas s1"
   sSQL = sSQL & " on        o1.schema_id = s1.schema_id"
   sSQL = sSQL & " inner    join sys.objects o2"
   sSQL = sSQL & " on        fk.referenced_object_id = o2.object_id"
   sSQL = sSQL & " inner    join sys.schemas s2"
   sSQL = sSQL & " on        o2.schema_id = s2.schema_id"
   sSQL = sSQL & " where    not    (    s1.name = s2.name"
   sSQL = sSQL & " and        o1.name = o2.name)"
   sSQL = sSQL & " )"
   sSQL = sSQL & " ,ordered_tables AS"
   sSQL = sSQL & " (        SELECT    s.name as schemaName"
   sSQL = sSQL & " ,        t.name as tableName"
   sSQL = sSQL & " ,        0 AS Level"
   sSQL = sSQL & " FROM    (    select    *"
   sSQL = sSQL & " From sys.Tables"
   sSQL = sSQL & " where    name <> 'sysdiagrams') t"
   sSQL = sSQL & " INNER    JOIN sys.schemas s"
   sSQL = sSQL & " on        t.schema_id = s.schema_id"
   sSQL = sSQL & " LEFT    OUTER JOIN fk_tables fk"
   sSQL = sSQL & " ON        s.name = fk.from_schema"
   sSQL = sSQL & " AND        t.name = fk.from_table"
   sSQL = sSQL & " Where fk.from_schema Is Null"
   sSQL = sSQL & " Union All"
   sSQL = sSQL & " SELECT    fk.from_schema"
   sSQL = sSQL & " ,        fk.from_table"
   sSQL = sSQL & " ,        ot.Level + 1"
   sSQL = sSQL & " FROM    fk_tables fk"
   sSQL = sSQL & " INNER    JOIN ordered_tables ot"
   sSQL = sSQL & " ON        fk.to_schema = ot.schemaName"
   sSQL = sSQL & " AND        fk.to_table = ot.tableName"
   sSQL = sSQL & " )select    distinct    ot.schemaName"
   sSQL = sSQL & " ,        ot.tableName"
   sSQL = sSQL & " ,        ot.Level"
   sSQL = sSQL & " from    ordered_tables ot"
   sSQL = sSQL & " inner    join ("
   sSQL = sSQL & " select    schemaName"
   sSQL = sSQL & " ,        tableName"
   sSQL = sSQL & " ,        MAX(Level) maxLevel"
   sSQL = sSQL & " From ordered_tables"
   sSQL = sSQL & " group    by schemaName,tableName"
   sSQL = sSQL & " ) mx"
   sSQL = sSQL & " on        ot.schemaName = mx.schemaName"
   sSQL = sSQL & " and        ot.tableName = mx.tableName"
   sSQL = sSQL & " and        mx.maxLevel = ot.Level"
   sSQL = sSQL & " order by ot.tableName asc"
   sSQL = sSQL & " end"

   Dim adrResult As ADODB.Recordset
   Set adrResult = New ADODB.Recordset
   adrResult.CursorLocation = adUseClient
   RWEB_Open
   
   'create temporary procedure
   cnRweb.Execute sSQL
   
   'execute procedure
   adrResult.Open "#SP_GetRelatedTable", cnRweb, adOpenStatic, adLockReadOnly
   
   'drop temporary procedure
   sSQL = "drop procedure #SP_GetRelatedTable"
   cnRweb.Execute sSQL
   
   Set adrResult.ActiveConnection = Nothing
   RWEB_Close

   Set GetRelationLevelTable = adrResult

End Function

Private Function FillRelationLevel(adr As ADODB.Recordset)
'AS-20141219
   If adrRelationLevel Is Nothing Then Exit Function
   If adrRelationLevel.RecordCount = 0 Then Exit Function
   
   If Not adr Is Nothing Then
      If adr.RecordCount > 0 Then
         adr.Sort = ""
         adr.MoveFirst
         Do While Not adr.EOF
         
            adrRelationLevel.MoveFirst
            adrRelationLevel.Find "tableName = '" & adr(1) & "'"
            If Not adrRelationLevel.EOF Then
               adr("Level") = adrRelationLevel("Level")
               adr.Update
            End If
         
            adr.MoveNext
         Loop
         
         adr.Sort = "Level Asc"
      End If
   End If
End Function

Private Function CreateBatchRecordsetFrom(adr As ADODB.Recordset)
   Dim adrTarget As ADODB.Recordset
   Set adrTarget = New ADODB.Recordset
   
   'create recordset structure
   adrTarget.Fields.Append "name1", adr.Fields(0).Type, adr.Fields(0).DefinedSize
   adrTarget.Fields.Append "name2", adr.Fields(1).Type, adr.Fields(1).DefinedSize
   adrTarget.Fields.Append "name3", adr.Fields(2).Type, adr.Fields(2).DefinedSize
   adrTarget.Fields.Append "name4", adr.Fields(3).Type, adr.Fields(3).DefinedSize
   adrTarget.Fields.Append "Level", adInteger
   adrTarget.Open
   
   'copy recordset data
   If adr.RecordCount > 0 Then
      adr.MoveFirst
      Do While Not adr.EOF
         adrTarget.AddNew
         adrTarget(0) = adr(0)
         adrTarget(1) = adr(1)
         adrTarget(2) = adr(2)
         adrTarget(3) = adr(3)
         adrTarget(4) = 0
         adrTarget.Update
         adr.MoveNext
      Loop
      
      adrTarget.Sort = "Level Asc"
   End If
   
   Set CreateBatchRecordsetFrom = adrTarget
   
End Function


Private Function CreateOrderedRelatedTables(adr As ADODB.Recordset) As ADODB.Recordset
   Dim adrResult As ADODB.Recordset
   
   Set adrResult = CreateBatchRecordsetFrom(adr)
   FillRelationLevel adrResult
   
   Set CreateOrderedRelatedTables = adrResult
End Function
