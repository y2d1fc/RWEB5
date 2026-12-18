Attribute VB_Name = "modMakeSQL"
Option Explicit

'==========================================================================
'
'Name: MakeSQL
'Desc: This module has no (GUI) interface but merely contains a single publicly
'accessible function (MakeSQL) that returns a SQL query statement.
'
'Original code: Mike McPheat
'Modified by: Rob Francis
'Modification date: 4th April 2006
'Modification description:
'* Created this module to store all of the SQL creation routines in
'* Extracted the functionality which was encased in a huge if statement
'  from the original ImportNode (1638 lines of code) and broke it up
'  to make it more manageable and maintainable.
'* Created a single SELECT statement that lists in a clear manner the
'  possible values that are handled and makes a call to the appropriate
'  SQL creation routines.
'* Created a generic SQL function called Generic1. Although this works it
'  did not cover as many of the conditions as first thought. An initial
'  cursory glance over the code saw a lot of repetition, and it was thought
'  that with perhaps 2 or 3 generic functions all conditions could be
'  catered for. Some of the remaining functions are still very similar.
'* Added comments to all code and tidied up some of the logic.
'* Improved the error handling (which began to show previously suppressed
'  errors)
'* Improved the SQL statement creation to be more robust in cases where
'  empty strings are encountered. These are now checked for and handled
'  correctly.
'
'Modified by: Rob Francis
'Modification date: 9th May 2006
'Modification description:
'* Split up the main SQL generation function into two separate ones. The
'  first searches based on GUIDs (usually primary key) while the second
'  uses names or other identifying columns.
'* Lookup tables that do not have a GUID as their primary key are explicitly
'  skipped over on the first pass and return a SQL string that will ALWAYS
'  result in an empty set.
'==========================================================================

Dim sAttribValue As String


'==========================================================================
'MakeSQLByGUID
'Desc: Returns a SQL query statement for lookup tables that have a GUID as
'their primary key. Other lookups are explicitly singled out to return a
'SQL string that will result in an empty result set.
'Note: If an error occurs then either an empty string is returned or
'a value of "NO_SQL". Previously, wherever the "NO_SQL" string occurred
'the code used to go to the next data row.
'==========================================================================
Public Function MakeSQLByGUID(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strSQL As String

    'Initialize the return value
    strSQL = ""
    
    'Apply the appropriate SQL creating function but only for lookups that have
    'a GUID as their primary key. Skip over other lookups, as they can be handled
    'by Name comparison instead.
    Select Case strTableName
        Case "LU_Basins"
            strSQL = NoResultSQL(strTableName)
        Case "LU_Formations"
            strSQL = NoResultSQL(strTableName)
        Case "LU_Litho_Dictionary"
            strSQL = NoResultSQL(strTableName)
        Case "LU_LithoType"
            strSQL = NoResultSQL(strTableName)
        Case "ShortCut_Table"
            strSQL = NoResultSQL(strTableName)
        Case Else
            strSQL = Generic2(ChildRow, strTableName, strKeyColName)
    End Select
    
    'Return the result
    MakeSQLByGUID = strSQL
End Function


'==========================================================================
'MakeSQLByName
'Desc: Returns a SQL query statement.
'Note: If an error occurs then either an empty string is returned or
'a value of "NO_SQL". Previously, wherever the "NO_SQL" string occurred
'the code used to go to the next data row.
'==========================================================================
Public Function MakeSQLByName(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByRef sTranslateFromAttribute As String) As String
Dim strSQL As String
Dim intCount As Integer
Dim blnMatch As Boolean

    'Initialize the return value
    strSQL = ""
    
    If (sTranslateFromAttribute <> "") Then
        sAttribValue = ChildRow.getAttribute(sTranslateFromAttribute)
        sAttribValue = DecodeXML(sAttribValue)
    End If
    
    'Apply the appropriate SQL creating function
    Select Case strTableName
        Case "LU_MasterContractors"
            strSQL = Generic2(ChildRow, strTableName, "ContractorName")
        Case "LU_Positions"
            strSQL = Generic2(ChildRow, strTableName, "PositionType")
        Case "LU_ContractorTypes"
            strSQL = Generic2(ChildRow, strTableName, "ContractorType")
        Case "LU_ContractorTypeLink"
            strSQL = GetContractorTypeLink(ChildRow, strTableName, strKeyColName)
        Case "LU_Basins"
            strSQL = Generic2(ChildRow, strTableName, "Basin_Name")
        Case "LU_Basins2"
            'This is not a separate table but an indicator for doing a second pass on the LU_Basins table
            strSQL = Generic2(ChildRow, "LU_Basins", "BasinID")
            'strSQL = Generic4(ChildRow, "LU_Basins", "Basin_Name", "BasinID")
        Case "LU_Formations"
            'Special case if formation lookup is part of a basin that was explicitly
            'inserted and not updated. Without this the user would be prompted to
            'update the formations referring to the original basin.
            blnMatch = False
            For intCount = 1 To modMain.colSpecialCaseBasins.Count
                If ChildRow.getAttribute("BasinID") = modMain.colSpecialCaseBasins.Item(intCount) Then
                    blnMatch = True
                End If
            Next
            
            If blnMatch Then
                'Definitely insert
                strSQL = NoResultSQL(strTableName)
            Else
                'Treat as usual
'                strSQL = Generic1(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute, _
'                modLUCollections.colFormations, "BasinID")
                'strSQL = Generic2(ChildRow, strTableName, "Formation_Name")
                strSQL = Generic4(ChildRow, strTableName, "Formation_Name", "BasinID", , True, , modLUCollections.colBasins)
                'If ChildRow.getAttribute("Formation_Name") = "Yellow Formation" Then Stop
            End If
        Case "LU_Cat_Primary"
            strSQL = Generic2(ChildRow, strTableName, "CatID")
        Case "LU_Cat_Main"
            strSQL = Generic3(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute, _
            modLUCollections.colCatPrimary, "CatID", "CatMainName")
        Case "LU_Cat_Minor"
            strSQL = GetCatMinor(ChildRow, strTableName, strKeyColName)
            'strSQL = Generic2(ChildRow, strTableName, strKeyColName, "CatMinorName")
        Case "LU_Doc_Cat_Main"
            strSQL = Generic1(ChildRow, strTableName, strKeyColName, sTranslateFromAttribute, _
            modLUCollections.colDocCatPrimary, "CatID")
        Case "LU_Doc_Cat_Minor"
            strSQL = GetDocCatMinor(ChildRow, strTableName, strKeyColName)
        Case "tblWLSTCodes"
            strSQL = GetWLSTCodes(ChildRow, strTableName, strKeyColName)
        Case "Wireline_Event_Codes"
            strSQL = GetWirelineEventCodes(ChildRow, strTableName, strKeyColName)
        Case "LU_LWD_SUBCLASS"
            strSQL = GetLWDSubClass(ChildRow, strTableName, strKeyColName)
        Case "LU_LWD_TOOL_MNEMONICS"
            strSQL = Generic2(ChildRow, strTableName, "ToolMnemonic")
        Case "LU_LWD_TOOL_SPECS"
            strSQL = GetLWDToolSpecs(ChildRow, strTableName, strKeyColName)
        Case "LU_LWD_TOOL_MEASTYPES"
            strSQL = Generic2(ChildRow, strTableName, "ToolMeasType_Desc")
        Case "LU_LithoType"
            strSQL = Generic2(ChildRow, strTableName, "Litho_Type")
        Case "LU_LithoType2"
            'This is not a separate table but an indicator for doing a second pass on the LU_LithoType table
            strSQL = Generic2(ChildRow, "LU_LithoType", "Litho_Type_Id")
        Case "LU_Litho_Dictionary"
            strSQL = GetLithoDictionary(ChildRow, strTableName, strKeyColName)
        Case "ShortCut_Table"
            strSQL = GetShortcutTable(ChildRow, strTableName, strKeyColName)
        Case "LU_Srvy_Types"
            strSQL = Generic2(ChildRow, strTableName, "Survey_Type")
        Case "LU_Well_Classification"
            strSQL = Generic2(ChildRow, strTableName, "Class_Name")
        Case "LU_Discuss"
            strSQL = Generic2(ChildRow, strTableName, "DisName")
    End Select
    
    'Return the result
    MakeSQLByName = strSQL
End Function
    


'==========================================================================
'Generic1
'Desc: This is a generic function that takes a large number of parameters
'and then applies them to create a SQL string. It makes use of collections
'that are publicly accessible from modLUCollections.
'Created 4th April 2006
'==========================================================================
Private Function Generic1(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal sTranslateFromAttribute As String, ByRef colX As Collection, _
ByVal strIDName As String) As String
Dim strRecSQL As String
Dim strIDHolder As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID value from the XML file
    strIDHolder = ChildRow.getAttribute(strIDName)
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    strIDHolder = colX(strIDHolder).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID value is not empty
    If strIDHolder <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
           
        'Add additional condition if appropriate
        If Not (strIDHolder = "") Then _
            strRecSQL = strRecSQL & " AND " & strIDName & " = " & modMain.SqlChar(strIDHolder)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    Generic1 = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(Generic1 [" & strTableName & "]) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function



'==========================================================================
'Generic3
'Desc: This is a generic function that takes a large number of parameters
'and then applies them to create a SQL string. It makes use of collections
'that are publicly accessible from modLUCollections.
'Created 19th April 2006
'==========================================================================
Private Function Generic3(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String, ByVal sTranslateFromAttribute As String, ByRef colX As Collection, _
ByVal strIDName As String, ByVal strIDName2 As String) As String
Dim strRecSQL As String
Dim strIDHolder As String
Dim strIDHolder2 As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID value from the XML file
    strIDHolder = ChildRow.getAttribute(strIDName)
    strIDHolder2 = ChildRow.getAttribute(strIDName2)
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    strIDHolder = colX(strIDHolder).TranslateID
    strIDHolder2 = colX(strIDHolder2).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID value is not empty
    If strIDHolder <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
           
        'Add additional condition if appropriate
        If Not (strIDHolder = "") Then _
            strRecSQL = strRecSQL & " AND " & strIDName & " = " & modMain.SqlChar(strIDHolder)
            
        'Add additional condition if appropriate
        If Not (strIDHolder2 = "") Then _
            strRecSQL = strRecSQL & " AND " & strIDName2 & " = " & modMain.SqlChar(strIDHolder2)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    Generic3 = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(Generic3 [" & strTableName & "]) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function




'==========================================================================
'GetContractorTypeLink
'==========================================================================
Private Function GetContractorTypeLink(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim strXMLContractorID As String
Dim strXMLContractorTypeID As String
Dim strTransContractorID As String
Dim strTransContractorTypeID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID values from the XML file
    strXMLContractorID = DecodeXML(ChildRow.getAttribute("ContractorID"))
    strXMLContractorTypeID = DecodeXML(ChildRow.getAttribute("ContractorTypeID"))
    
    'Use the ID value as the key to get the ID from the translation collection.
    'Here we are using the ContractorTypeID from the destination database's
    'LU_ContractorTypes table, as well as the ContractorID from the destination
    'database's LU_MasterContractors table.
    On Error Resume Next
    strTransContractorID = colMasterContractors(strXMLContractorID).TranslateID
    strTransContractorTypeID = colContractorTypes(strXMLContractorTypeID).TranslateID
    On Error GoTo err_handler
    
    'If no translation exists, use current value.
    If strTransContractorID = "" Then strTransContractorID = strXMLContractorID
    If strTransContractorTypeID = "" Then strTransContractorTypeID = strXMLContractorTypeID
    
    'Check if the ID values are not empty.
    If strTransContractorID = "" Or strTransContractorTypeID = "" Then
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    Else
        'Create the initial part of the SQL string
        strRecSQL = "SELECT " & strKeyColName & " FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (strTransContractorTypeID = "") Then _
            strRecSQL = strRecSQL & " AND ContractorTypeID = " & modMain.SqlChar(strTransContractorTypeID)
       
       'Add additional condition if appropriate
        If Not (strTransContractorID = "") Then _
            strRecSQL = strRecSQL & " AND ContractorID = " & SqlChar(strTransContractorID)
    End If
    
    'Return result and exit function
    GetContractorTypeLink = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetContractorTypeLink) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function




'==========================================================================
'GetCatMinor
'==========================================================================
Private Function GetCatMinor(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTransCatID As String
Dim sTransCatMainID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID values from the XML file
    sTransCatID = ChildRow.getAttribute("CatID")
    sTransCatMainID = ChildRow.getAttribute("CatMainID")
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    sTransCatID = colCatPrimary(sTransCatID).TranslateID
    sTransCatMainID = colCatMain(sTransCatMainID).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID values are not empty.
    If sTransCatID <> "" And sTransCatMainID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        If Not (sTransCatID = "") Then _
            strRecSQL = strRecSQL & " AND CatID = " & modMain.SqlChar(sTransCatID)
            
        'Add additional condition if appropriate
        If Not (sTransCatMainID = "") Then _
            strRecSQL = strRecSQL & " AND CatMainID = " & modMain.SqlChar(sTransCatMainID)
            
        
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetCatMinor = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetCatMinor) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function




'==========================================================================
'GetDocCatMinor
'==========================================================================
Private Function GetDocCatMinor(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTransCatID As String
Dim sTransCatMainID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID values from the XML file
    sTransCatID = ChildRow.getAttribute("CatID")
    sTransCatMainID = ChildRow.getAttribute("CatMainID")
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    sTransCatID = colDocCatPrimary(sTransCatID).TranslateID
    sTransCatMainID = colDocCatMain(sTransCatMainID).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID values are not empty.
    If sTransCatID <> "" And sTransCatMainID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        If Not (sTransCatID = "") Then _
            strRecSQL = strRecSQL & " AND CatID = " & modMain.SqlChar(sTransCatID)
            
        'Add additional condition if appropriate
        If Not (sTransCatMainID = "") Then _
            strRecSQL = strRecSQL & " AND CatMainID = " & modMain.SqlChar(sTransCatMainID)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetDocCatMinor = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetDocCatMinor) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function



'==========================================================================
'GetWLSTCodes
'==========================================================================
Private Function GetWLSTCodes(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sSTCodeType As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ST code value from the XML file
    sSTCodeType = ChildRow.getAttribute("STCodeType")
    
    'Check if the code value is not empty
    If sSTCodeType <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT " & strKeyColName & " FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        'Although this check has been made at a higher level, I have opted to leave
        'the check here as a failsafe incase the conditions for the IF statement change. (RF)
        If Not (sSTCodeType = "") Then _
            strRecSQL = strRecSQL & " AND STCodeType = " & modMain.SqlChar(sSTCodeType)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetWLSTCodes = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetWLSTCodes) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'GetWirelineEventCodes
'==========================================================================
Private Function GetWirelineEventCodes(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTranLogCodeID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID value from the XML file
    sTranLogCodeID = ChildRow.getAttribute("LCAuto")
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    sTranLogCodeID = colWirelineLogCodes(sTranLogCodeID).TranslateID
    On Error GoTo err_handler
                  
    'Check if the ID value is not empty
    If sTranLogCodeID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        'Although this check has been made at a higher level, I have opted to leave
        'the check here as a failsafe incase the conditions for the IF statement change. (RF)
        If Not (sTranLogCodeID = "") Then _
            strRecSQL = strRecSQL & " AND LCAuto = " & modMain.SqlChar(sTranLogCodeID)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetWirelineEventCodes = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetWirelineEventCodes) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'GetLWDSubClass
'==========================================================================
Private Function GetLWDSubClass(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTranLWDClassID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID value from the XML file
    sTranLWDClassID = ChildRow.getAttribute("Class_ID")
    
    'Use the ID value as the key to get the ID from the translation collection
    On Error Resume Next
    sTranLWDClassID = colLWDClass(sTranLWDClassID).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID value is not empty
    If sTranLWDClassID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT " & strKeyColName & " FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        'Although this check has been made at a higher level, I have opted to leave
        'the check here as a failsafe incase the conditions for the IF statement change. (RF)
        If Not (sTranLWDClassID = "") Then _
            strRecSQL = strRecSQL & " AND Class_ID = " & modMain.SqlChar(sTranLWDClassID)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetLWDSubClass = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetLWDSubClass) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'GetLWDToolSpecs
'==========================================================================
Private Function GetLWDToolSpecs(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTranToolMeasTypeID As String
Dim sTranServiceCoID As String
Dim sTranToolMnemonicID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID values from the XML file
    sTranToolMeasTypeID = ChildRow.getAttribute("ToolMeasType_ID")
    sTranServiceCoID = ChildRow.getAttribute("ServiceCo_ID")
    sTranToolMnemonicID = ChildRow.getAttribute("ToolMnemonic_Id")
    
    'Use the ID values as the key to get the ID from the translation collection
    On Error Resume Next
    sTranToolMeasTypeID = colLWDToolMeasTypes(sTranToolMeasTypeID).TranslateID
    sTranServiceCoID = colMasterContractors(sTranServiceCoID).TranslateID
    sTranToolMnemonicID = colLWDToolMnemonics(sTranToolMnemonicID).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID values are not empty
    If sTranToolMeasTypeID <> "" And sTranServiceCoID <> "" And sTranToolMnemonicID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT " & strKeyColName & " FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        If Not (sTranToolMeasTypeID = "") Then _
            strRecSQL = strRecSQL & " AND ToolMeasType_ID = " & modMain.SqlChar(sTranToolMeasTypeID)
            
        'Add additional condition if appropriate
        If Not (sTranServiceCoID = "") Then _
            strRecSQL = strRecSQL & " AND ServiceCo_ID = " & modMain.SqlChar(sTranServiceCoID)
            
        'Add additional condition if appropriate
        If Not (sTranToolMnemonicID = "") Then _
            strRecSQL = strRecSQL & " AND ToolMnemonic_Id = " & modMain.SqlChar(sTranToolMnemonicID)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetLWDToolSpecs = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetLWDToolSpecs) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'GetLithoDictionary
'Modified by: Rob Francis
'Modification date: 9 May 2006
'Modification: Now uses translation collection for the Litho_Type_Id
'==========================================================================
Private Function GetLithoDictionary(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim sTranLithoTypeID As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Get the ID value from the XML file
    sTranLithoTypeID = ChildRow.getAttribute("Litho_Type_Id")
    
    'Use the ID value as the key to get the ID from the translation collection.
    'Not often will there be a key/translation so this will often throw an error.
    On Error Resume Next
    sTranLithoTypeID = colLithoTypes(sTranLithoTypeID).TranslateID
    On Error GoTo err_handler
    
    'Check if the ID value is not empty
    If sTranLithoTypeID <> "" Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT " & strKeyColName & " FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " = " & SqlChar(sAttribValue)
           
        'Add additional condition if appropriate
        If Not (sTranLithoTypeID = "") Then _
            strRecSQL = strRecSQL & " AND Litho_Type_Id = " & modMain.SqlChar(sTranLithoTypeID)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetLithoDictionary = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetLithoDictionary) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'GetShortcutTable
'==========================================================================
Private Function GetShortcutTable(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strKeyColName As String) As String
Dim strRecSQL As String
Dim strExpansion As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    strExpansion = DecodeXML(ChildRow.getAttribute("Expansion"))
    
    If (strExpansion <> "") And (strKeyColName <> "") And (strTableName <> "") Then
        'Create the initial part of the SQL string
        strRecSQL = "SELECT * FROM " & strTableName
        
        'We add the WHERE clause with a condition that is always true and requires
        'no real processing power to compute. This allows additional conditions to
        'be easily added without any complication.
        strRecSQL = strRecSQL & " WHERE 1=1"
        
        'Add additional condition if appropriate
        If Not (sTranslateFromAttribute = "") And Not (sAttribValue = "") Then _
            strRecSQL = strRecSQL & " AND " & sTranslateFromAttribute & " COLLATE Latin1_General_CS_AS = " & SqlChar(sAttribValue)
            
        'Add additional condition if appropriate
        If Not (strExpansion = "") Then _
            strRecSQL = strRecSQL & " AND Expansion COLLATE Latin1_General_CS_AS =" & SqlChar(strExpansion)
    Else
        'Supply a value that can be used at the calling end to act appropriately
        strRecSQL = "NO_SQL"
    End If
    
    'Return result and exit function
    GetShortcutTable = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(GetShortcutTable) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function



'==========================================================================
'Generic2
'Desc: This function will return a SQL string appropriate for comparing
'between destination DB based on the passed strIDName column.
'Created 6th April 2006
'==========================================================================
Private Function Generic2(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strIDName As String) As String
Dim strRecSQL As String
Dim strIDHolder As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Returns the XML value
    strIDHolder = DecodeXML(ChildRow.getAttribute(strIDName))

    'Create the initial part of the SQL string
    strRecSQL = "SELECT * FROM " & strTableName
    
    'We add the WHERE clause with a condition that is always true and requires
    'no real processing power to compute. This allows additional conditions to
    'be easily added without any complication.
    strRecSQL = strRecSQL & " WHERE 1=1"
       
    'Add additional condition if appropriate
    strRecSQL = strRecSQL & " AND " & strIDName & " = " & modMain.SqlChar(strIDHolder)
    
    'Return result and exit function
    Generic2 = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(Generic2 [" & strTableName & "]) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function



'==========================================================================
'Generic4
'Desc: This function will return a SQL string appropriate for comparing
'between destination DB based on the passed strIDName columns. Note that
'this generic function does NOT use translation by default.
'Created 10th May 2006
'==========================================================================
Private Function Generic4(ByVal ChildRow As IXMLDOMElement, ByVal strTableName As String, _
ByVal strIDName1 As String, _
ByVal strIDName2 As String, _
Optional ByVal blnTranslateID1 As Boolean = False, _
Optional ByVal blnTranslateID2 As Boolean = False, _
Optional ByRef colID1 As Collection = Nothing, _
Optional ByRef colID2 As Collection = Nothing) As String
Dim strRecSQL As String
Dim strIDHolder1 As String
Dim strIDHolder2 As String
On Error GoTo err_handler

    'Initialize the return value
    strRecSQL = ""
    
    'Returns the XML value
    On Error Resume Next
    strIDHolder1 = DecodeXML(ChildRow.getAttribute(strIDName1))
    strIDHolder2 = DecodeXML(ChildRow.getAttribute(strIDName2))
    
    'Get translations if necessary
    If blnTranslateID1 Then strIDHolder1 = colID1(strIDHolder1).TranslateID
    If blnTranslateID2 Then strIDHolder2 = colID2(strIDHolder2).TranslateID
    On Error GoTo err_handler

    'Create the initial part of the SQL string
    strRecSQL = "SELECT * FROM " & strTableName
    
    'We add the WHERE clause with a condition that is always true and requires
    'no real processing power to compute. This allows additional conditions to
    'be easily added without any complication.
    strRecSQL = strRecSQL & " WHERE 1=1"
       
    'Add additional condition if appropriate
    If strIDName1 <> "" Then
        strRecSQL = strRecSQL & " AND " & strIDName1 & " = " & modMain.SqlChar(strIDHolder1)
    End If
    
    'Add additional condition if appropriate
    If strIDName1 <> "" Then
        strRecSQL = strRecSQL & " AND " & strIDName2 & " = " & modMain.SqlChar(strIDHolder2)
    End If
    
    'Return result and exit function
    Generic4 = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(Generic4 [" & strTableName & "]) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function


'==========================================================================
'NoResultSQL
'Desc: This function will return a SQL string that is guaranteed to return
'an empty result set.
'Created 9 May 2006
'==========================================================================
Private Function NoResultSQL(ByVal strTableName As String) As String
Dim strRecSQL As String
On Error GoTo err_handler
    
    'Create the initial part of the SQL string
    strRecSQL = "SELECT * FROM " & strTableName
    
    'We add the WHERE clause with a condition that is always FALSE. This causes
    'non results to be returned in the recordset and the code will move on to
    'name comparison.
    strRecSQL = strRecSQL & " WHERE 1=2"
    
    'Return result and exit function
    NoResultSQL = strRecSQL
    Exit Function
    
err_handler:
    If modMain.DEBUG_ON Then
        modLogFile.AddToErrorLog "(NoResultSQL [" & strTableName & "]) Err: " & Err.Number & " - " & Err.Description
        nErrors = nErrors + 1
    End If
End Function

