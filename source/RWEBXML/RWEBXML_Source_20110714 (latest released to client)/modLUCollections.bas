Attribute VB_Name = "modLUCollections"

Option Explicit

'Declare publicly accessible collections
Public colDiscussXLate As Collection
Public colMasterContractors As Collection
Public colContractorTypes As Collection
Public colContractorTypeLink As Collection
Public colWellClassification As Collection
Public colWellElevations As Collection
Public colGasTypes As Collection
Public colPositions As Collection
Public colIntegrityCode As Collection
Public colGeometryTypes As Collection
Public colCatPrimary As Collection
Public colCatMain As Collection
Public colCatMinor As Collection
Public colBasins As Collection
Public colFormations As Collection
Public colDocCatPrimary As Collection
Public colDocCatMain As Collection
Public colDocCatMinor As Collection
Public colSrvyTypes As Collection
Public colWLSTCodes As Collection
Public colWirelineLogCodes As Collection
Public colWirelineEventCodes As Collection
Public colLWDTelemetryTypes As Collection
Public colLWDClass As Collection
Public colLWDSubClass As Collection
Public colLWDDataQuality As Collection
Public colLWDToolMeasTypes As Collection
Public colLWDToolMnemonics As Collection
Public colLWDToolSpec As Collection
Public colLithoTypes As Collection
Public colLithoDictionary As Collection
Public colShortcut As Collection
Public colWorkingXLate As Collection
Public colCountry As Collection
Public colWellFTIR As Collection
Public colWellPlanning As Collection
Public colFTIRSample As Collection
Public colFTIRReport As Collection
Public colFTIROther As Collection
Public colIntLitSta As Collection
Public colIntLitTbl As Collection
Public colWLPVAttr As Collection



'==========================================================================
'InitCollection
'Desc: This function will not only intialise a collection but also assigns
'the newly initialised collection to the calling collection.
'So if A, B and C are collections
'A = InitCollection( B )  would intialise B but assign B to A
'so at this point looking at A you would see the contents of B
'
'A = InitCollection( C )  would intialise C but assign C to A
'so at this point looking at A you would see the contents of C
'but B still exists and still contains all its contents.
'==========================================================================
'Private Function InitCollection(oCollection As Collection) '(old definition)
Private Function InitCollection(ByRef oCollection As Collection) As Collection
   Set oCollection = New Collection
   Set InitCollection = oCollection
End Function


'==========================================================================
'InitLookupTranslationCollection
'Desc: This subroutine will initialise a lookup collection and assign the
'working translate collection (colWorkingXLate) to it.
'==========================================================================
Public Sub InitLookupTranslationCollection(ByVal sTableName As String)

   modImpExp.IsSpecialCase = False
   
   Select Case sTableName
      Case "LU_Discuss"
         Set colWorkingXLate = InitCollection(colDiscussXLate) 'Set colDiscussXLate = New Collection
         sTranslateFromAttribute = "DisName"
      
      Case "LU_MasterContractors"
         Set colWorkingXLate = InitCollection(colMasterContractors) 'Set colMasterContractors = New Collection
         sTranslateFromAttribute = "ContractorName"

      Case "LU_ContractorTypes"
         Set colWorkingXLate = InitCollection(colContractorTypes) 'Set colContractorTypes = New Collection
         sTranslateFromAttribute = "ContractorType"
   
      Case "LU_ContractorTypeLink"
         Set colWorkingXLate = InitCollection(colContractorTypeLink)
         sTranslateFromAttribute = ""
         modImpExp.IsSpecialCase = True
      
      Case "LU_Well_Classification"
         Set colWorkingXLate = InitCollection(colWellClassification)
         sTranslateFromAttribute = "Class_Name"
      
      Case "LU_Well_Elevations"
         Set colWorkingXLate = InitCollection(colWellElevations)
         sTranslateFromAttribute = "Elevation_Code"
      
      Case "Gas_Types"
         Set colWorkingXLate = InitCollection(colGasTypes)
         sTranslateFromAttribute = "Gas_Type"
      
      Case "LU_Positions"
         Set colWorkingXLate = InitCollection(colPositions)
         sTranslateFromAttribute = "PositionType"
      
      Case "LU_IntegrityCodeTable"
         Set colWorkingXLate = InitCollection(colIntegrityCode)
         sTranslateFromAttribute = "Test_Type"
      
      Case "GeometryTypes"
         Set colWorkingXLate = InitCollection(colGeometryTypes)
         sTranslateFromAttribute = "GeometryDescr"
      
      Case "LU_Cat_Primary"
         Set colWorkingXLate = InitCollection(colCatPrimary)
         sTranslateFromAttribute = "CatName"
      
      Case "LU_Cat_Main"
         Set colWorkingXLate = InitCollection(colCatMain)
         sTranslateFromAttribute = "CatMainName"
         modImpExp.IsSpecialCase = True
      
      Case "LU_Cat_Minor"
         Set colWorkingXLate = InitCollection(colCatMinor)
         sTranslateFromAttribute = "CatMinorName"
         modImpExp.IsSpecialCase = True
   
      Case "LU_Basins"
         Set colWorkingXLate = InitCollection(colBasins)
         sTranslateFromAttribute = "Basin_Name"
      
      Case "LU_Formations"
         Set colWorkingXLate = InitCollection(colFormations)
         sTranslateFromAttribute = "Formation_Name"
         modImpExp.IsSpecialCase = True
   
      Case "LU_Doc_Cat_Primary"
         Set colWorkingXLate = InitCollection(colDocCatPrimary)
         sTranslateFromAttribute = "CatName"
      
      Case "LU_Doc_Cat_Main"
         Set colWorkingXLate = InitCollection(colDocCatMain)
         sTranslateFromAttribute = "CatMainName"
         modImpExp.IsSpecialCase = True
      
      Case "LU_Doc_Cat_Minor"
         Set colWorkingXLate = InitCollection(colDocCatMinor)
         sTranslateFromAttribute = "CatMinorName"
         modImpExp.IsSpecialCase = True
   
      Case "LU_Srvy_Types"
         Set colWorkingXLate = InitCollection(colSrvyTypes)
         sTranslateFromAttribute = "Survey_Type"
      
      Case "tblWLSTCodes"
         Set colWorkingXLate = InitCollection(colWLSTCodes)
         sTranslateFromAttribute = "STDesc"
         modImpExp.IsSpecialCase = True
   
      Case "Wireline_Log_Codes"
         Set colWorkingXLate = InitCollection(colWirelineLogCodes)
         sTranslateFromAttribute = "Log_Description"
      
      Case "Wireline_Event_Codes"
         Set colWorkingXLate = InitCollection(colWirelineEventCodes)
         sTranslateFromAttribute = "Event_Description"
         modImpExp.IsSpecialCase = True
   
      Case "LU_LWD_TELEMETRYTYPES"
         Set colWorkingXLate = InitCollection(colLWDTelemetryTypes)
         sTranslateFromAttribute = "TelemetryType_Desc"
   
      Case "LU_LWD_CLASS"
         Set colWorkingXLate = InitCollection(colLWDClass)
         sTranslateFromAttribute = "Class_Name"
      
      Case "LU_LWD_SUBCLASS"
         Set colWorkingXLate = InitCollection(colLWDSubClass)
         sTranslateFromAttribute = "SubClass_Name"
         modImpExp.IsSpecialCase = True
   
      Case "LU_LWD_DATAQUALITY"
         Set colWorkingXLate = InitCollection(colLWDDataQuality)
         sTranslateFromAttribute = "Data_Quality_Desc"
      
      Case "LU_LWD_TOOL_MEASTYPES"
         Set colWorkingXLate = InitCollection(colLWDToolMeasTypes)
         sTranslateFromAttribute = "ToolMeasType_Desc"
      
      Case "LU_LWD_TOOL_MNEMONICS"
         Set colWorkingXLate = InitCollection(colLWDToolMnemonics)
         sTranslateFromAttribute = "ToolMnemonic"
      
      Case "LU_LWD_TOOL_SPECS"
         Set colWorkingXLate = InitCollection(colLWDToolSpec)
         sTranslateFromAttribute = "ToolSpec_Desc"
         modImpExp.IsSpecialCase = True
         
      Case "LU_LithoType"
         Set colWorkingXLate = InitCollection(colLithoTypes)
         sTranslateFromAttribute = "Litho_Type_Id"
         modImpExp.IsSpecialCase = True
   
      Case "LU_Litho_Dictionary"
         Set colWorkingXLate = InitCollection(colLithoDictionary)
         sTranslateFromAttribute = "Long_Desc"
         modImpExp.IsSpecialCase = True
   
      Case "ShortCut_Table"
         Set colWorkingXLate = InitCollection(colShortcut)
         sTranslateFromAttribute = "Shortcut"
         modImpExp.IsSpecialCase = True
         
      Case "LU_Country"
         Set colWorkingXLate = InitCollection(colCountry)
         sTranslateFromAttribute = "Country_Id"
         
      Case "Well_FTIR"
         Set colWorkingXLate = InitCollection(colWellFTIR)
         sTranslateFromAttribute = "WFTIRAuto"
         
      Case "Well_Planning"
         Set colWorkingXLate = InitCollection(colWellFTIR)
         sTranslateFromAttribute = "WPLAuto"
         
      Case "FTiR_Sample"
         Set colWorkingXLate = InitCollection(colFTIRSample)
         sTranslateFromAttribute = "FSAuto"
         
      Case "FTiR_Other"
         Set colWorkingXLate = InitCollection(colFTIROther)
         sTranslateFromAttribute = "FOAuto"
         
      Case "FTiR_Report"
         Set colWorkingXLate = InitCollection(colFTIRReport)
         sTranslateFromAttribute = "FRAuto"
        
      Case "WLPView_Attribute"
         Set colWorkingXLate = InitCollection(colWLPVAttr)
         sTranslateFromAttribute = "PVAtAuto"
        
      Case "Interpretive_Lithology_State"
         Set colWorkingXLate = InitCollection(colIntLitSta)
         sTranslateFromAttribute = "ILAuto"
      
      Case "Interpretive_Lithology_Table"
         Set colWorkingXLate = InitCollection(colIntLitTbl)
         sTranslateFromAttribute = "COAuto"
        
      Case Else
         Set colWorkingXLate = Nothing
         sTranslateFromAttribute = ""
         MsgBox "Undetermined Translation for " & SqlChar(sTableName), vbExclamation, "Determine translation"
   End Select

End Sub


'==========================================================================
'AddExistingTranslation
'Desc: Add translation to collection
'==========================================================================
Public Sub AddExistingTranslation(ByVal strTableName As String, ByVal varXMLValue As Variant, ByVal varDBValue As Variant, ByRef ChildRow As IXMLDOMElement)
    'Create translation class object
    Set oXLateData = New CTranslateParams
    
    'Set the XML value and the value to translate it to (DB value)
    oXLateData.ObsoleteID = varXMLValue
    oXLateData.TranslateID = varDBValue
    
    If sTranslateFromAttribute <> "" Then
        oXLateData.TranslateName = DecodeXML(ChildRow.getAttribute(sTranslateFromAttribute))
        On Error Resume Next
        
        'Add the translation object to the collection
        colWorkingXLate.Add oXLateData, varXMLValue
        
        If Err.Number <> 0 Then
            If Err = 457 Then 'This key is already associated with an element of this collection
                colWorkingXLate(varXMLValue).ObsoleteID = oXLateData.ObsoleteID
                colWorkingXLate(varXMLValue).TranslateID = oXLateData.TranslateID
                colWorkingXLate(varXMLValue).TranslateName = oXLateData.TranslateName
            End If
        End If
        If modMain.DEBUG_ON Then modLogFile.AddToInsertLog "Adding Translation for " & strTableName & ": '" & oXLateData.TranslateName & "'"
    End If
    
End Sub
