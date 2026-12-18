VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StdFunctions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"CFields"
Option Explicit

Private cn As ADODB.Connection

Private mvarAvailFields As CFields
Private mvarExportFields As Collection
Private mvarExportModule As WizModuleConstants
Public ExportDepthField As String
Private ExportDepthFieldCaption As String
Public ExportTableName As String
Public ExportTableFromClause As String
Public ExportTableIDField As String
Public ExportAdditionalOrderField As String
Public ExportAdditionalWhere As String
Public ExportKeyField As String
Public ExportKeyValue As String
Public ExportFileName As String
Public ExportOpenFile As Boolean
Public ExportDepthFrom As Single
Public ExportDepthTo As Single

Public ExportSingleRow As Boolean
Public ExportLithologiesAvailable As Boolean

Public ExportHeader As Boolean
Public ExportUnits As Boolean
Public Delimeter As String

Public Enum WizModuleConstants
   wzNoModule = 0
   wzWirelinePressure
   wzSidewallCoring
   wzRotarySidewallCoring
   wzFormationTops
   wzCasing
   wzCoring
   wzCoringDescriptions
   wzCuttingsDescriptions
   wzSurvey
End Enum

Public Property Get AvailFields() As CFields
    If mvarAvailFields Is Nothing Then
        Set mvarAvailFields = New CFields
    End If

    Set AvailFields = mvarAvailFields
End Property
Public Property Set AvailFields(vData As CFields)
    Set mvarAvailFields = vData
End Property


Public Property Let ExportModule(vData As WizModuleConstants)
    mvarExportModule = vData
End Property
Public Property Get ExportModule() As WizModuleConstants
    ExportModule = mvarExportModule
End Property


Public Property Get ExportFields() As Collection
    If mvarExportFields Is Nothing Then
        Set mvarExportFields = New Collection
    End If

    Set ExportFields = mvarExportFields
End Property
Public Property Set ExportFields(vData As Collection)
    Set mvarExportFields = vData
End Property


'local variable(s) to hold property value(s)
'Private mvarConnectionString As String
'Private mvarWellID As String
'Private mvarHoleID As String


'Properties
'===========

Public Property Let ConnectionString(ByVal vData As String)
   'mvarConnectionString = vData
   g_ConnectionString = vData
   '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=DESKTOP02;User ID=sa;Password=sa;Initial Catalog=Conoco_Rig;Data Provider=SQLOLEDB.1"
   'WellID = "{62411386-D2E6-4203-9DF2-2B91BAACFB4A}"
   'HoleID = "{7BEA8059-5CDD-4F35-AAB0-86C716827B20}"

End Property
Public Property Get ConnectionString() As String
    ConnectionString = g_ConnectionString
End Property

Public Property Let WellID(ByVal vData As String)
    g_WellID = vData
End Property
Public Property Get WellID() As String
    WellID = g_WellID
End Property

Public Property Let UnitStr(ByVal vData As String)
    g_UnitStr = vData
End Property
Public Property Get UnitStr() As String
    UnitStr = g_UnitStr
End Property


Public Property Let HoleID(ByVal vData As String)
    g_HoleID = vData
End Property
Public Property Get HoleID() As String
    HoleID = g_HoleID
End Property


Public Property Let UserSet(ByVal vData As String)
    g_UserSet = vData
End Property
Public Property Get UserSet() As String
    UserSet = g_UserSet
End Property


'Methods
'========

Public Sub Export(Optional ByVal WizModule As WizModuleConstants = wzNoModule)
Dim oForm As frmExport
Dim oFormSuite As frmExportSuite
Dim oFormFile As frmExportFile
Dim oFormSection As frmExportSection
Dim oFormFinish As frmExportFinish

Dim WizState  As WizStateConstants

Dim lWizStep As Integer
Dim oField As CField
Dim lRetVal As Long
Dim oldWizModule As WizModuleConstants

   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_ConnectionString
   g_CU.Load g_ConnectionString, g_UnitStr
   
   'Implement Starting module later
   '================================
   
   'If WizModule = wzNoModule Then
      lWizStep = 1
      WizState = wzNoState
   'Else
   '   ExportModule = WizModule
   '   WizState = wzNext
   '   lWizStep = 2
   'End If
   
   ExportSingleRow = False
   
   Do While WizState <> wzFinish And WizState <> wzCancel
      Select Case lWizStep
         Case 1   'Export Section
            oldWizModule = ExportModule
            
            Set oFormSection = New frmExportSection
            Set oFormSection.StdFuncs = Me
            
            oFormSection.Show vbModal ', Me
            WizState = oFormSection.State
            
            'Grab selected parameters
            If WizState = wzNext Then
            
               If ExportModule <> oldWizModule Then
                  Set ExportFields = New Collection
                  ExportFileName = ""
                  ExportDepthField = ""
                  ExportDepthFrom = 0
                  ExportDepthTo = 0
               End If
            
               Select Case ExportModule
                  Case wzWirelinePressure
                     ExportTableName = "Wireline_Pressure_Data_Table"
                     ExportTableFromClause = "LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID RIGHT OUTER JOIN " _
                           & " Wireline_Pressure_Data_Table ON Well_Formation_Tops_Table.FTAuto = Wireline_Pressure_Data_Table.FTAuto "
                     ExportKeyField = "WRAuto"
                     ExportTableIDField = "WPDAuto"
                     ExportAdditionalOrderField = ""
                     ExportAdditionalWhere = ""
                     ExportLithologiesAvailable = False
                     
                  Case wzSidewallCoring
                     ExportTableName = "SWC_Shot_Table"
                     ExportTableFromClause = "LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID RIGHT OUTER JOIN " _
                           & " SWC_Shot_Table ON Well_Formation_Tops_Table.FTAuto = SWC_Shot_Table.FTAuto "
                     ExportKeyField = "WRAuto"
                     ExportTableIDField = "SWCAuto"
                     ExportAdditionalOrderField = "SWC_Descriptions_Table.Seq"
                     ExportAdditionalWhere = ""
                     ExportTableFromClause = " LU_Litho_Dictionary RIGHT OUTER JOIN " _
                           & " SWC_Descriptions_Table ON LU_Litho_Dictionary.Litho_Id = SWC_Descriptions_Table.Lithology_Qualifier LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary LU_Litho_Dictionary_1 ON SWC_Descriptions_Table.Lithology = LU_Litho_Dictionary_1.Litho_Id RIGHT OUTER JOIN " _
                           & " LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID RIGHT OUTER JOIN " _
                           & " SWC_Shot_Table ON Well_Formation_Tops_Table.FTAuto = SWC_Shot_Table.FTAuto ON " _
                           & " SWC_Descriptions_Table.SWCAuto = SWC_Shot_Table.SWCAuto"
                     ExportLithologiesAvailable = True
                                      
                  Case wzCuttingsDescriptions
                     ExportTableName = "Cuttings_Description_Header_Table"
                     ExportKeyField = "HoleID"
                     ExportTableIDField = "CDAuto"
                     ExportTableFromClause = "Cuttings_Lithology_Table LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary ON Cuttings_Lithology_Table.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary LU_Litho_Dictionary_1 ON Cuttings_Lithology_Table.Lithology = LU_Litho_Dictionary_1.Litho_Id RIGHT OUTER JOIN " _
                           & " Cuttings_Description_Header_Table ON Cuttings_Lithology_Table.CDAuto = Cuttings_Description_Header_Table.CDAuto "
                     ExportAdditionalOrderField = "Cuttings_Lithology_Table.Seq"
                     ExportAdditionalWhere = ""
                     ExportLithologiesAvailable = True
                  
                  Case wzFormationTops
                     ExportTableName = "Well_Formation_Tops_Table"
                     ExportKeyField = "HoleID"
                     ExportTableIDField = "FTAuto"
                     ExportTableFromClause = "Well_Formation_Tops_Table LEFT OUTER JOIN " _
                           & " LU_Basins ON Well_Formation_Tops_Table.BasinID = LU_Basins.BasinID LEFT OUTER JOIN " _
                           & " LU_Formations ON Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID"
                     ExportAdditionalWhere = "UserSetID=" & g_UserSet
                     ExportAdditionalOrderField = "Well_Formation_Tops_Table.Seq"
                     ExportLithologiesAvailable = False
                     
                  Case wzCoring
                     ExportTableName = "Core_Header_Table"
                     ExportKeyField = "HoleID"
                     ExportTableIDField = "CHAuto"
                     
                     ExportTableFromClause = "LU_ContractorTypeLink INNER JOIN " _
                           & " LU_MasterContractors ON LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID RIGHT OUTER JOIN " _
                           & " Core_Header_Table ON LU_ContractorTypeLink.ContractorTypeLinkID = Core_Header_Table.ContractorTypeLinkID LEFT OUTER JOIN " _
                           & " LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID ON " _
                           & " Core_Header_Table.FTAuto = Well_Formation_Tops_Table.FTAuto"
                     ExportAdditionalWhere = "" 'UserSetID=" & g_UserSet
                     ExportAdditionalOrderField = "Core_Header_Table.Seq"
                     ExportLithologiesAvailable = False
                  
                  Case wzCoringDescriptions
                     ExportTableName = "Core_Chips_Table"
                     ExportKeyField = "CHAuto"
                     ExportTableIDField = "CCAuto"
                     
                     ExportTableFromClause = "Core_Chips_Table "
                     ExportTableFromClause = "Core_Descriptions_Table LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary ON Core_Descriptions_Table.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary LU_Litho_Dictionary_1 ON Core_Descriptions_Table.Lithology = LU_Litho_Dictionary_1.Litho_Id RIGHT OUTER JOIN " _
                           & " Core_Chips_Table ON Core_Descriptions_Table.CCAuto = Core_Chips_Table.CCAuto "
                     ExportAdditionalWhere = "" 'UserSetID=" & g_UserSet
                     ExportAdditionalOrderField = "" 'Core_Header_Table.Seq"
                     ExportLithologiesAvailable = True

                  Case wzCasing
                     ExportTableName = "Well_Casing_Table"
                     ExportKeyField = "HoleID"
                     ExportTableIDField = "WCAuto"
                     
                     ExportTableFromClause = "Well_Casing_Table INNER JOIN LU_IntegrityCodeTable ON Well_Casing_Table.Test_Type_Code = LU_IntegrityCodeTable.Test_Type_Code"
                     ExportAdditionalWhere = "" 'UserSetID=" & g_UserSet
                     ExportAdditionalOrderField = "Well_Casing_Table.Seq"
                     
                  Case wzRotarySidewallCoring
                     ExportTableName = "tblMcores"
                     ExportTableFromClause = "LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID RIGHT OUTER JOIN " _
                           & " tblMcores ON Well_Formation_Tops_Table.FTAuto = SWC_Shot_Table.FTAuto "
                     ExportKeyField = "WRAuto"
                     ExportTableIDField = "MCAuto"
                     ExportAdditionalOrderField = "tblMCoreDescriptions.Seq"
                     ExportAdditionalWhere = ""
                     ExportTableFromClause = " LU_Litho_Dictionary RIGHT OUTER JOIN " _
                           & " tblMCoreDescriptions ON LU_Litho_Dictionary.Litho_Id = tblMCoreDescriptions.Lithology_Qualifier LEFT OUTER JOIN " _
                           & " LU_Litho_Dictionary LU_Litho_Dictionary_1 ON tblMCoreDescriptions.Lithology = LU_Litho_Dictionary_1.Litho_Id RIGHT OUTER JOIN " _
                           & " LU_Formations INNER JOIN " _
                           & " Well_Formation_Tops_Table ON LU_Formations.FormationID = Well_Formation_Tops_Table.FormationID RIGHT OUTER JOIN " _
                           & " tblMcores ON Well_Formation_Tops_Table.FTAuto = tblMcores.FTAuto ON " _
                           & " tblMCoreDescriptions.MCAuto = tblMcores.MCAuto"
                     ExportLithologiesAvailable = True
                     
                  Case Else
                     MsgBox "Module not currently implemented for export.", vbInformation
                     WizState = wzNoState
               End Select
            End If
            
            Set oFormSection = Nothing
            
         Case 2   'Export Suite/Run
            If ExportModule = wzWirelinePressure Or ExportModule = wzSidewallCoring _
               Or ExportModule = wzCoringDescriptions Or ExportModule = wzRotarySidewallCoring _
            Then
               Set oFormSuite = New frmExportSuite
               Set oFormSuite.StdFuncs = Me
               
               oFormSuite.Show vbModal ', Me
               WizState = oFormSuite.State
               
               'Grab selected parameters
               If WizState = wzNext Then
                  ExportKeyValue = oFormSuite.LoggingRunID
               End If
               
               Set oFormSuite = Nothing
            End If
            
            If ExportModule = wzCuttingsDescriptions Or ExportModule = wzFormationTops _
               Or ExportModule = wzCoring Or ExportModule = wzCasing _
            Then
               ExportKeyValue = g_HoleID
            End If
            
         Case 3   'Export
            Set oForm = New frmExport
            Set oForm.StdFuncs = Me
         
            oForm.sTableName = ExportTableName '"Wireline_Pressure_Data_Table"
            oForm.sKeyField = ExportKeyField '"WRAuto"
            
            'oForm.sKeyValue = SqlChar(frmWLPressureHeader.lCurrentLoggingRun)
            oForm.sKeyValue = SqlChar(ExportKeyValue) 'sLogRunID)
            
            Set mvarAvailFields = New CFields
            'Set mvarExportFields = New Collection
            
            With mvarAvailFields
               Select Case ExportModule
                  Case wzWirelinePressure
                     .Add ExportTableName & "." & "Pretest_Number", "Pretest Number", False, False
                     .Add ExportTableName & "." & "Programmed_Number", "Programmed Number", False, False
                     .Add ExportTableName & "." & "Mini_pretest_Number", "Mini Pretest Number", False, False
      
                     '.Add ExportTableName & "." & "Pretest_Depth_MD", "Pretest Depth MD (" & g_CU.Label(ExportTableName, "Pretest_Depth_MD") & ")", True, False
                     '.Add ExportTableName & "." & "Programmed_Depth_MD", "Programmed Depth MD (" & g_CU.Label(ExportTableName, "Programmed_Depth_MD") & ")", True, False
                     '.Add ExportTableName & "." & "Pretest_Depth_TVDSS", "Pretest Depth TVDSS (" & g_CU.Label(ExportTableName, "Pretest_Depth_TVDSS") & ")", True, False
                     '.Add ExportTableName & "." & "Programmed_Depth_TVDSS", "Programmed Depth TVDSS (" & g_CU.Label(ExportTableName, "Programmed_Depth_TVDSS") & ")", True, False
                     .Add ExportTableName & "." & "Pretest_Depth_MD", "Pretest Depth MD", True, False
                     .Add ExportTableName & "." & "Programmed_Depth_MD", "Programmed Depth MD", True, False
                     .Add ExportTableName & "." & "Pretest_Depth_TVDSS", "Pretest Depth TVDSS", True, False
                     .Add ExportTableName & "." & "Programmed_Depth_TVDSS", "Programmed Depth TVDSS", True, False
      
                     .Add "LU_Formations.Formation_Name", "Formation", False, False
                     .Add ExportTableName & "." & "Set_Time", "Set Time", False, False
                     '.Add ExportTableName & "." & "Hydrostatic_before_psia", "Hydrostatic Before (" & g_CU.Label(ExportTableName, "Hydrostatic_before_psia") & "a)", False, False
                     .Add ExportTableName & "." & "Hydrostatic_before_psia", "Hydrostatic Before Absolute", False, False
                     '.Add ExportTableName & "." & "Hydrostatic_before_psig", "Hydrostatic Before (" & g_CU.Label(ExportTableName, "Hydrostatic_before_psig") & "g)", False, False
                     .Add ExportTableName & "." & "Hydrostatic_before_psig", "Hydrostatic Beforeg Gravity", False, False
                     .Add ExportTableName & "." & "Start_DD_Time", "Start Draw Down Time", False, False
                     .Add ExportTableName & "." & "Draw_Down_Volume", "Draw Down Volume", False, False
                     '.Add ExportTableName & "." & "IFP_psia", "IFP (" & g_CU.Label(ExportTableName, "IFP_psia") & ")", False, False
                     .Add ExportTableName & "." & "IFP_psia", "IFP Absolute", False, False
                     .Add ExportTableName & "." & "Time_Fill_Up", "Time Fill Up", False, False
                     '.Add ExportTableName & "." & "FFP_psia", "FFP (" & g_CU.Label(ExportTableName, "FFP_psia") & ")", False, False
                     .Add ExportTableName & "." & "FFP_psia", "FFP Absolute", False, False
                     '.Add ExportTableName & "." & "ISIP_psia", "ISIP (" & g_CU.Label(ExportTableName, "ISIP_psia") & ")", False, False
                     .Add ExportTableName & "." & "ISIP_psia", "ISIP Absolute", False, False
                     .Add ExportTableName & "." & "Start_Shut_in_Time", "Start Shut in Time", False, False
                     '.Add ExportTableName & "." & "FSIP_psia", "FSIP (" & g_CU.Label(ExportTableName, "FSIP_psia") & ")", False, False
                     .Add ExportTableName & "." & "FSIP_psia", "FSIP Absolute", False, False
                     .Add ExportTableName & "." & "End_Shut_in_Time", "End Shut in Time", False, False
                     '.Add ExportTableName & "." & "Gauge_Temperature", "Gauge Temperature (" & g_CU.Label(ExportTableName, "Gauge_Temperature") & ")", False, False
                     .Add ExportTableName & "." & "Gauge_Temperature", "Gauge Temperature", False, False
                     '.Add ExportTableName & "." & "Hydrostatic_after_psia", "Hydrostatic After (" & g_CU.Label(ExportTableName, "Hydrostatic_after_psia") & "a)", False, False
                     .Add ExportTableName & "." & "Hydrostatic_after_psia", "Hydrostatic After Absolute", False, False
                     '.Add ExportTableName & "." & "Hydrostatic_after_psig", "Hydrostatic After (" & g_CU.Label(ExportTableName, "Hydrostatic_after_psig") & "g)", False, False
                     .Add ExportTableName & "." & "Hydrostatic_after_psig", "Hydrostatic After Gravity", False, False
                     '.Add ExportTableName & "." & "Mobility", "Mobility (" & g_CU.Label(ExportTableName, "Mobility") & ")", False, False
                     .Add ExportTableName & "." & "Mobility", "Mobility", False, False
                     .Add ExportTableName & "." & "Pretest_Result", "Pretest Result", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
                     .Add ExportTableName & "." & "Sample_Taken", "Sample Taken", False, False
                     .Add ExportTableName & "." & "Gas_Point", "Gas Point", False, False
                     .Add ExportTableName & "." & "Gas_Series", "Gas Series", False, False
                     .Add ExportTableName & "." & "Oil_Point", "Oil Point", False, False
                     .Add ExportTableName & "." & "Oil_Series", "Oil Series", False, False
                     .Add ExportTableName & "." & "Water_Point", "Water Point", False, False
                     .Add ExportTableName & "." & "Water_Series", "Water Series", False, False
                     .Add ExportTableName & "." & "Outlier_Point", "Outlier Point", False, False
                     .Add ExportTableName & "." & "Outlier_Series", "Outlier Series", False, False
                     .Add ExportTableName & "." & "Start_Pumpout_Time", "Start Pumpout Time", False, False
                     .Add ExportTableName & "." & "End_Pumpout_Time", "End Pumpout Time", False, False
                     '.Add ExportTableName & "." & "Minimum_Pressure_psia", "Minimum Pressure (" & g_CU.Label(ExportTableName, "Minimum_Pressure_psia") & ")", False, False
                     .Add ExportTableName & "." & "Minimum_Pressure_psia", "Minimum Pressure Absolute", False, False
                     '.Add ExportTableName & "." & "Volume_Pumped", "Volume Pumped (" & g_CU.Label(ExportTableName, "Volume_Pumped") & ")", False, False
                     .Add ExportTableName & "." & "Volume_Pumped", "Volume Pumped", False, False
                     .Add ExportTableName & "." & "OFA_Colour", "OFA Colour", False, False
                     .Add ExportTableName & "." & "OFA_Fluid_Type", "OFA Fluid Type", False, False
                     '.Add ExportTableName & "." & "Resistivity_Initial", "Resistivity Initial (" & g_CU.Label(ExportTableName, "Resistivity_Initial") & ")", False, False
                     .Add ExportTableName & "." & "Resistivity_Initial", "Resistivity Initial", False, False
                     '.Add ExportTableName & "." & "Resistivity_End", "Resistivity End (" & g_CU.Label(ExportTableName, "Resistivity_End") & ")", False, False
                     .Add ExportTableName & "." & "Resistivity_End", "Resistivity End", False, False
                     .Add ExportTableName & "." & "Variable_Throttle", "Variable Throttle", False, False
                     .Add ExportTableName & "." & "Throttle_setting", "Throttle Setting", False, False
                     .Add ExportTableName & "." & "Open_To_Chamber_Time", "Open To Chamber Time", False, False
                     .Add ExportTableName & "." & "Seal_Chamber_Time", "Seal Chamber Time", False, False
                  
                  Case wzSidewallCoring
                     .Add ExportTableName & "." & "Shot_Number", "Shot Number", False, False
                     .Add ExportTableName & "." & "SWC_Number", "SWC Number", False, False
      
                     '.Add ExportTableName & "." & "SWC_Depth", "SWC Depth (" & g_CU.Label(ExportTableName, "SWC_Depth") & ")", True, False
                     .Add ExportTableName & "." & "SWC_Depth", "SWC Depth", True, False
      
                     .Add "LU_Formations.Formation_Name", "Formation", False, False
                     .Add ExportTableName & "." & "Bullet_Type", "Bullet Type", False, False
                     .Add ExportTableName & "." & "Ring_Size", "Ring Size", False, False
                     '.Add ExportTableName & "." & "Charge_Size", "Charge Size (" & g_CU.Label(ExportTableName, "Charge_Size") & ")", False, False
                     .Add ExportTableName & "." & "Charge_Size", "Charge Size", False, False
                     .Add ExportTableName & "." & "Charge_Type", "Charge Type", False, False
                     '.Add ExportTableName & "." & "GR", "GR (" & g_CU.Label(ExportTableName, "GR") & ")", False, False
                     .Add ExportTableName & "." & "GR", "GR", False, False
                     '.Add ExportTableName & "." & "Sonic_Delta_t", "Sonic (" & g_CU.Label(ExportTableName, "Sonic_Delta_t") & ")", False, False
                     .Add ExportTableName & "." & "Sonic_Delta_t", "Sonic", False, False
                     '.Add ExportTableName & "." & "Caliper_size", "Caliper Size (" & g_CU.Label(ExportTableName, "Caliper_size") & ")", False, False
                     .Add ExportTableName & "." & "Caliper_size", "Caliper Size", False, False
                     .Add ExportTableName & "." & "Expected_Lithology", "Expected Lithology", False, False
                     .Add ExportTableName & "." & "Summary", "Summary", False, False
                     .Add ExportTableName & "." & "Shot_Type", "Shot Type", False, False
                     '.Add ExportTableName & "." & "Wire_Length", "Wire Length (" & g_CU.Label(ExportTableName, "Wire_Length") & ")", False, False
                     .Add ExportTableName & "." & "Wire_Length", "Wire Length", False, False
                     '.Add ExportTableName & "." & "Tension_Pull", "Tension Pull (" & g_CU.Label(ExportTableName, "Tension_Pull") & ")", False, False
                     .Add ExportTableName & "." & "Tension_Pull", "Tension Pull", False, False
                     .Add ExportTableName & "." & "Result", "Result", False, False
                     '.Add ExportTableName & "." & "Recovery_Length", "Recovery Length (" & g_CU.Label(ExportTableName, "Recovery_Length") & ")", False, False
                     .Add ExportTableName & "." & "Recovery_Length", "Recovery Length", False, False
                     .Add ExportTableName & "." & "Recovery_Quality", "Recovery Quality", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
                     
                     .Add "SWC_Descriptions_Table" & "." & "Seq", "Lithology Sequence", False, True
                     .Add "LU_Litho_Dictionary" & "." & "Long_Desc", "Lithology Qualifier", False, True
                     .Add "LU_Litho_Dictionary_1" & "." & "Long_Desc", "Lithology", False, True
                     .Add "SWC_Descriptions_Table" & "." & "Lithology_PC", "Lithology Percentage", False, True
                     .Add "SWC_Descriptions_Table" & "." & "Descriptions", "Lithology Description", False, True
                     .Add "SWC_Descriptions_Table" & "." & "Fluorescence_PC", "Fluorescence Percentage", False, True
                     .Add "SWC_Descriptions_Table" & "." & "Fluorescence", "Fluorescence Description", False, True
                      
                  Case wzCuttingsDescriptions
                     '.Add ExportTableName & "." & "Interval_Top_Depth", "Top Depth (" & g_CU.Label(ExportTableName, "Interval_Top_Depth") & ")", True, False
                     '.Add ExportTableName & "." & "Interval_Bottom_Depth", "Bottom Depth (" & g_CU.Label(ExportTableName, "Interval_Bottom_Depth") & ")", True, False
                     '.Add ExportTableName & "." & "Sample_Interval", "Interval (" & g_CU.Label(ExportTableName, "Sample_Interval") & ")", False, False
                     .Add ExportTableName & "." & "Interval_Top_Depth", "Top Depth", True, False
                     .Add ExportTableName & "." & "Interval_Bottom_Depth", "Bottom Depth", True, False
                     .Add ExportTableName & "." & "Sample_Interval", "Interval", False, False
                     .Add ExportTableName & "." & "Int_Date", "Interval Date", False, False
                     .Add ExportTableName & "." & "Summary", "Summary", False, False
                     .Add ExportTableName & "." & "Calcimetry_Ca", "Calcimetry Ca", False, False
                     .Add ExportTableName & "." & "Calcimetry_mg", "Calcimetry Mg", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
      
                     .Add "Cuttings_Lithology_Table" & "." & "Seq", "Lithology Sequence", False, True
                     .Add "LU_Litho_Dictionary" & "." & "Long_Desc", "Lithology Qualifier", False, True
                     .Add "LU_Litho_Dictionary_1" & "." & "Long_Desc", "Lithology", False, True
                     .Add "Cuttings_Lithology_Table" & "." & "Lithology_pc", "Lithology Percentage", False, True
                     .Add "Cuttings_Lithology_Table" & "." & "Descriptions", "Lithology Description", False, True
                     .Add "Cuttings_Lithology_Table" & "." & "Fluorescence_PC", "Fluorescence Percentage", False, True
                     .Add "Cuttings_Lithology_Table" & "." & "Fluorescence", "Fluorescence Description", False, True
      
                  Case wzFormationTops
                     .Add "LU_Formations" & "." & "Formation_Name", "Formation", False, False
                     .Add "LU_Basins" & "." & "Basin_Name", "Basin", False, False
                     '.Add ExportTableName & "." & "Depth_Prognosis_MD", "Depth Prognosis MD (" & g_CU.Label(ExportTableName, "Depth_Prognosis_MD") & ")", True, False
                     .Add ExportTableName & "." & "Depth_Prognosis_MD", "Depth Prognosis MD", True, False
                     '.Add ExportTableName & "." & "Depth_Prognosis_TVD", "Depth Prognosis TVD (" & g_CU.Label(ExportTableName, "Depth_Prognosis_TVD") & ")", True, False
                     .Add ExportTableName & "." & "Depth_Prognosis_TVD", "Depth Prognosis TVD", True, False
                     '.Add ExportTableName & "." & "Actual_Prognosis_MD", "Actual Prognosis MD (" & g_CU.Label(ExportTableName, "Actual_Prognosis_MD") & ")", True, False
                     .Add ExportTableName & "." & "Actual_Prognosis_MD", "Actual MD", True, False
                     '.Add ExportTableName & "." & "Actual_Prognosis_TVD", "Actual Prognosis TVD (" & g_CU.Label(ExportTableName, "Actual_Prognosis_TVD") & ")", True, False
                     .Add ExportTableName & "." & "Actual_Prognosis_TVD", "Actual TVD", True, False
                     .Add ExportTableName & "." & "ThicknessMD", "Thickness MD", False, False
                     .Add ExportTableName & "." & "ThicknessTVT", "Thickness TVT", False, False
                     .Add ExportTableName & "." & "Picks_Based_On", "Picks Based On", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
                     
                  Case wzCoring
                     '.Add ExportTableName & "." & "Start_Depth", "Start Depth (" & g_CU.Label(ExportTableName, "Start_Depth") & ")", True, False
                     .Add ExportTableName & "." & "Start_Depth", "Start Depth", True, False
                     '.Add ExportTableName & "." & "End_Depth", "End Depth (" & g_CU.Label(ExportTableName, "End_Depth") & ")", True, False
                     .Add ExportTableName & "." & "End_Depth", "End Depth", True, False
                     .Add ExportTableName & "." & "Core_Date", "Core Date", False, False
                     .Add ExportTableName & "." & "Core_Number", "Core Number", False, False
                     .Add "LU_Formations" & "." & "Formation_Name", "Formation", False, False
                     .Add "LU_MasterContractors" & "." & "ContractorName", "Contractor Name", False, False
                     '.Add ExportTableName & "." & "Core_Diameter", "Core Diameter (" & g_CU.Label(ExportTableName, "Core_Diameter") & ")", False, False
                     .Add ExportTableName & "." & "Core_Diameter", "Core Diameter", False, False
                     '.Add ExportTableName & "." & "Hole_Size", "Hole Size (" & g_CU.Label(ExportTableName, "Hole_Size") & ")", False, False
                     .Add ExportTableName & "." & "Hole_Size", "Hole Size", False, False
                     '.Add ExportTableName & "." & "Outer_Barrel_Length", "Outer Barrel Length (" & g_CU.Label(ExportTableName, "Outer_Barrel_Length") & ")", False, False
                     .Add ExportTableName & "." & "Outer_Barrel_Length", "Outer Barrel Length", False, False
                     .Add ExportTableName & "." & "Inner_Barrel_Type", "Inner Barrel Type", False, False
                     .Add ExportTableName & "." & "Mud_Type", "Mud Type", False, False
                     '.Add ExportTableName & "." & "Mud_Weight", "Mud Weight (" & g_CU.Label(ExportTableName, "Mud_Weight") & ")", False, False
                     .Add ExportTableName & "." & "Mud_Weight", "Mud Weight", False, False
                     'ROP - Rate of Penetration
                     '.Add ExportTableName & "." & "ROP_Min", "ROP Min (" & g_CU.Label(ExportTableName, "ROP_Min") & ")", False, False
                     .Add ExportTableName & "." & "ROP_Min", "ROP Min", False, False
                     '.Add ExportTableName & "." & "ROP_Max", "ROP Max (" & g_CU.Label(ExportTableName, "ROP_Max") & ")", False, False
                     .Add ExportTableName & "." & "ROP_Max", "ROP Max", False, False
                     '.Add ExportTableName & "." & "ROP_Avg", "ROP Average (" & g_CU.Label(ExportTableName, "ROP_Avg") & ")", False, False
                     .Add ExportTableName & "." & "ROP_Avg", "ROP Average", False, False
                     .Add ExportTableName & "." & "Bit_Type", "Bit Type", False, False
                     '.Add ExportTableName & "." & "Recovery_Length", "Recovery Length (" & g_CU.Label(ExportTableName, "Recovery_Length") & ")", False, False
                     .Add ExportTableName & "." & "Recovery_Length", "Recovery Length", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
                  
                  Case wzCoringDescriptions
                     '.Add ExportTableName & "." & "Chip_Depth", "Chip Depth (" & g_CU.Label(ExportTableName, "Chip_Depth") & ")", True, False
                     .Add ExportTableName & "." & "Chip_Depth", "Chip Depth", True, False
                     .Add ExportTableName & "." & "Chip_Number", "Chip Number", False, False
                     .Add ExportTableName & "." & "Summary", "Summary", False, False
                     .Add ExportTableName & "." & "Comments", "Comments", False, False
                     
                     .Add "Core_Descriptions_Table" & "." & "Seq", "Lithology Sequence", False, True
                     .Add "LU_Litho_Dictionary" & "." & "Long_Desc", "Lithology Qualifier", False, True
                     .Add "LU_Litho_Dictionary_1" & "." & "Long_Desc", "Lithology", False, True
                     .Add "Core_Descriptions_Table" & "." & "Lithology_pc", "Lithology Percentage", False, True
                     .Add "Core_Descriptions_Table" & "." & "Descriptions", "Lithology Description", False, True
                     .Add "Core_Descriptions_Table" & "." & "Fluorescence_PC", "Fluorescence Percentage", False, True
                     .Add "Core_Descriptions_Table" & "." & "Fluorescence", "Fluorescence Description", False, True
                     .Add "Core_Descriptions_Table" & "." & "Comments", "Lithology Comments", False, True
                  
                  Case wzCasing
                     '.Add ExportTableName & "." & "Shoe", "Shoe Depth MD (" & g_CU.Label(ExportTableName, "Shoe") & ")", True, False
                     .Add ExportTableName & "." & "Shoe", "Shoe Depth MD", True, False
                     '.Add ExportTableName & "." & "Shoe_Depth_TVDRT", "Shoe Depth TVDRT (" & g_CU.Label(ExportTableName, "Shoe_Depth_TVDRT") & ")", True, False
                     .Add ExportTableName & "." & "Shoe_Depth_TVDRT", "Shoe Depth TVDRT", True, False
                     '.Add ExportTableName & "." & "Hole_Depth", "Hole Depth MD (" & g_CU.Label(ExportTableName, "Hole_Depth") & ")", True, False
                     .Add ExportTableName & "." & "Hole_Depth", "Hole Depth MD", True, False
                     '.Add ExportTableName & "." & "Hole_Depth_TVDRT", "Hole Depth TVDRT (" & g_CU.Label(ExportTableName, "Hole_Depth_TVDRT") & ")", True, False
                     .Add ExportTableName & "." & "Hole_Depth_TVDRT", "Hole Depth TVDRT", True, False
                     '.Add ExportTableName & "." & "Test_Depth", "Test Depth (" & g_CU.Label(ExportTableName, "Test_Depth") & ")", True, False
                     .Add ExportTableName & "." & "Test_Depth", "Test Depth", True, False
                     .Add ExportTableName & "." & "CsgSetDateTime", "CsgSetDateTime", False, False
                     .Add ExportTableName & "." & "String", "String", False, False
                     '.Add ExportTableName & "." & "Weight", "Weight (" & g_CU.Label(ExportTableName, "Weight") & ")", False, False
                     .Add ExportTableName & "." & "Weight", "Weight", False, False
                     '.Add ExportTableName & "." & "Casing_ID", "Casing ID (" & g_CU.Label(ExportTableName, "Casing_ID") & ")", False, False
                     .Add ExportTableName & "." & "Casing_ID", "Casing Inner Diameter", False, False
                     '.Add ExportTableName & "." & "Casing_OD", "Casing OD (" & g_CU.Label(ExportTableName, "Casing_OD") & ")", False, False
                     .Add ExportTableName & "." & "Casing_OD", "Casing Outer Diameter", False, False
                     '.Add ExportTableName & "." & "Hole_Size", "Hole Size (" & g_CU.Label(ExportTableName, "Hole_Size") & ")", False, False
                     .Add ExportTableName & "." & "Hole_Size", "Hole Size", False, False
                     .Add ExportTableName & "." & "Casing_Grade", "Casing Grade", False, False
                     .Add ExportTableName & "." & "Casing_Thread", "Casing Thread", False, False
                     '.Add ExportTableName & "." & "Integrity_Test", "Integrity Test (" & g_CU.Label(ExportTableName, "Integrity_Test") & ")", False, False
                     .Add ExportTableName & "." & "Integrity_Test", "Integrity Test", False, False
                     .Add "LU_IntegrityCodeTable" & "." & "Test_Type", "Test Type Code", False, False
                     .Add ExportTableName & "." & "TestDateTime", "Test Date Time", False, False
                  
                  Case wzRotarySidewallCoring
                     '.Add ExportTableName & "." & "Core_Depth", "Core Depth (" & g_CU.Label(ExportTableName, "Core_Depth") & ")", True, False
                     .Add ExportTableName & "." & "Core_Depth", "Core Depth", True, False
                     .Add ExportTableName & "." & "coreno", "Core Number", False, False
                     .Add "LU_Formations.Formation_Name", "Formation", False, False
                     .Add ExportTableName & "." & "Summary", "Summary", False, False
                     '.Add ExportTableName & "." & "coring_time", "Coring Time (" & g_CU.Label(ExportTableName, "coring_time") & ")", False, False
                     .Add ExportTableName & "." & "coring_time", "Coring Time", False, False
                     '.Add ExportTableName & "." & "bit_travel", "Bit Travel (" & g_CU.Label(ExportTableName, "bit_travel") & ")", False, False
                     .Add ExportTableName & "." & "bit_travel", "Bit Travel", False, False
                     .Add ExportTableName & "." & "pc_cut", "Percentage Cut", False, False
                     '.Add ExportTableName & "." & "cut_length", "Cut Length (" & g_CU.Label(ExportTableName, "cut_length") & ")", False, False
                     .Add ExportTableName & "." & "cut_length", "Cut Length", False, False
                     '.Add ExportTableName & "." & "rec_length", "Recovery Length (" & g_CU.Label(ExportTableName, "rec_length") & ")", False, False
                     .Add ExportTableName & "." & "rec_length", "Recovery Length", False, False
                     .Add ExportTableName & "." & "rec_quality", "Recovery Quality", False, False
                     .Add ExportTableName & "." & "sep_disk", "Sep Disk", False, False
                     .Add ExportTableName & "." & "sep_disk_type", "Sep Disk Type", False, False
                     .Add ExportTableName & "." & "Comments", "Lithology Comments", False, True
                     
                     .Add "tblMCoreDescriptions" & "." & "Seq", "Lithology Sequence", False, True
                     .Add "LU_Litho_Dictionary" & "." & "Long_Desc", "Lithology Qualifier", False, True
                     .Add "LU_Litho_Dictionary_1" & "." & "Long_Desc", "Lithology", False, True
                     .Add "tblMCoreDescriptions" & "." & "Lithology_pc", "Lithology Percentage", False, True
                     .Add "tblMCoreDescriptions" & "." & "Descriptions", "Lithology Description", False, True
                     .Add "tblMCoreDescriptions" & "." & "Fluorescence_PC", "Fluorescence Percentage", False, True
                     .Add "tblMCoreDescriptions" & "." & "Fluorescence", "Fluorescence Description", False, True
                  
                  
                  Case Else
                     MsgBox "Module not currently implemented for export.", vbInformation
                     WizState = wzNoState
               End Select
            End With
            
            If WizState <> wzNoState Then
               oForm.Show vbModal ', Me
               WizState = oForm.State
            Else
               WizState = wzBack
            End If
            
            'Grab selected parameters
            If WizState = wzNext Then
            End If
            
            Set oForm = Nothing
      
         Case 4   'Export File
            Set oFormFile = New frmExportFile
            Set oFormFile.StdFuncs = Me
            
            oFormFile.Show vbModal ', Me
            WizState = oFormFile.State
            'sLogRunID = oFormSuite.LoggingRunID
            
            'Grab selected parameters
            'If WizState = wzNext Then
            '   ExportFileName = oFormFile.ExportFileName
            'End If
            Set oFormFile = Nothing
         
         Case 5   'Finish
            Set oFormFinish = New frmExportFinish
            Set oFormFinish.StdFuncs = Me
            
            oFormFinish.Show vbModal ', Me
            WizState = oFormFinish.State
            'sLogRunID = oFormSuite.LoggingRunID
            Set oFormFinish = Nothing

         
         Case Else
            MsgBox "Whoops! - " & lWizStep
            WizState = wzCancel
      End Select
   
      'DoEvents
   
      If WizState = wzBack Then
         lWizStep = lWizStep - 1
      ElseIf WizState = wzNext Then
         lWizStep = lWizStep + 1
      End If
   
      If WizState = wzFinish Then
         
         'Export the stuff.....
         If ExportData Then
         
            If ExportOpenFile Then
               On Error Resume Next
               On Error GoTo 0
               lRetVal = ShellExecute(0&, vbNullString, ExportFileName, vbNullString, "", SW_SHOWNORMAL)
               On Error GoTo 0
            Else
               MsgBox "Export Finished", vbInformation
            End If
         Else
            WizState = wzNoState
         End If
      End If
   Loop
   

  
End Sub


Private Sub Class_Initialize()
   Set cn = New ADODB.Connection
End Sub


Private Sub Class_Terminate()
   Set mvarAvailFields = Nothing
   Set mvarExportFields = Nothing
   
   If Not (cn Is Nothing) Then
      If cn.State <> adStateClosed Then
         cn.Close
      End If
      Set cn = Nothing
   End If
End Sub


Private Function ExportData() As Boolean
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim lVar As Long
Dim sTxt As String
Dim oField As ADODB.Field
Dim bDoneOne As Boolean
Dim sDelim As String
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim nExportFields As Long
Dim oAvailField As CField
Dim sMsg As String

Dim sIDField As String
Dim sLastIDField As String
Dim bProcessTranOnly As Boolean
Dim bExportField As Boolean
Dim sDepthFld As String
Dim iofs As Long
Dim sngDepthFrom As Single
Dim sngDepthTo As Single

   sDepthFld = ExportDepthField
   iofs = InStr(1, sDepthFld, ".")
   If iofs > 0 Then
      sDepthFld = Mid$(sDepthFld, iofs + 1)
   End If
   
   sngDepthFrom = Format(g_CU.storeY(ExportTableName, sDepthFld, ExportDepthFrom), "0.000")
   sngDepthTo = Format(g_CU.storeY(ExportTableName, sDepthFld, ExportDepthTo), "0.000")

   On Error GoTo err_handler
   
   sSQL = "SELECT " & ExportTableName & "." & ExportTableIDField  '& ExportDepthField     'cboDepthColumn.Text
   
   nExportFields = mvarExportFields.Count
   For lVar = 1 To nExportFields
      'If lVar <> 1 Then
         sSQL = sSQL & "," & mvarAvailFields(mvarExportFields(lVar)).DataField
      'Else
      '   sSQL = sSQL & mvarAvailFields(mvarExportFields(lVar)).DataField
      'End If
   Next lVar
   
   'sSQL = sSQL & " FROM " & ExportTableName
   sSQL = sSQL & " FROM " & ExportTableFromClause
   If Trim$(ExportKeyField) <> "" And Trim$(CStr(ExportKeyValue)) <> "" Then
      sSQL = sSQL & " WHERE " & ExportTableName & "." & ExportKeyField & "=" & SqlChar(ExportKeyValue)
      If Trim$(ExportAdditionalWhere) <> "" Then
         sSQL = sSQL & " AND " & ExportAdditionalWhere
      End If
      If ExportDepthFrom > 0 Then
         sSQL = sSQL & " AND " & ExportDepthField & " >= " & sngDepthFrom
      End If
      If ExportDepthTo > 0 Then
         sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
      End If
   Else
      If Trim$(ExportAdditionalWhere) <> "" Then
         sSQL = sSQL & " WHERE " & ExportAdditionalWhere
         If ExportDepthFrom > 0 Then
            sSQL = sSQL & " AND " & ExportDepthField & " >= " & sngDepthFrom
         End If
         If ExportDepthTo > 0 Then
            sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
         End If
      Else
         If ExportDepthFrom > 0 Then
            sSQL = sSQL & " WHERE " & ExportDepthField & " >= " & sngDepthFrom
            If ExportDepthTo > 0 Then
               sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
            End If
         Else
            If ExportDepthTo > 0 Then
               sSQL = sSQL & " WHERE " & ExportDepthField & " <= " & sngDepthTo
            End If
         End If
      End If
   End If
   sSQL = sSQL & " ORDER BY " & ExportDepthField 'cboDepthColumn.Text
   If Len(ExportAdditionalOrderField) > 0 Then
      sSQL = sSQL & "," & ExportAdditionalOrderField
   End If
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   'rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   rs.Open sSQL, g_Conn, adOpenKeyset, adLockBatchOptimistic, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If Not rs.EOF Then
      
      Set oFS = New Scripting.FileSystemObject
      Set oTS = oFS.CreateTextFile(ExportFileName, True)
            
      'Header
      '-------
      If ExportHeader Then
         bDoneOne = False
         'For Each oField In rs.Fields
         'For Each oAvailField In mvarAvailFields
         nExportFields = mvarExportFields.Count
         For lVar = 1 To nExportFields
            If Not bDoneOne Then
               sTxt = ""
               bDoneOne = True
            Else
               sTxt = sTxt & Delimeter
            End If
            
            sTxt = sTxt & FormatExportText(mvarAvailFields(mvarExportFields(lVar)).DisplayName)
         Next lVar   'Next
         oTS.WriteLine sTxt
      End If
      
      'Units
      '-------
      If ExportUnits Then
         bDoneOne = False
         For Each oField In rs.Fields
            If oField.Name <> ExportTableIDField Then
               If Not bDoneOne Then
                  sTxt = ""
                  bDoneOne = True
               Else
                  sTxt = sTxt & Delimeter
               End If
               
               On Error Resume Next
               Err.Clear
               sTxt = sTxt & FormatExportText(g_CU.Label(ExportTableName, oField.Name))
               If Err.Number <> 0 Then
                  sTxt = sTxt & FormatExportText("")
               End If
               On Error GoTo 0
            End If
         Next
         oTS.WriteLine sTxt
      End If
      
      'Data
      '-----
      
      sTxt = ""
      sIDField = ""
      sLastIDField = "<<>>"
      
      bDoneOne = False
      Do While Not rs.EOF
         For Each oField In rs.Fields
            
            If oField.Name = ExportTableIDField Then
               sIDField = oField.Value
               If sIDField <> sLastIDField Then
                  If Len(sTxt) <> 0 Then
                     oTS.WriteLine sTxt
                  End If
                  sTxt = ""
                  
                  If ExportSingleRow Then
                     sLastIDField = sIDField    'This facility keeps all data on one line
                  End If
                  
                  bProcessTranOnly = False
                  bDoneOne = False
               Else
                  bProcessTranOnly = True
               End If
            
            Else
               bExportField = False
               
               If Not bProcessTranOnly Then
                  bExportField = True
               Else
                  'Check if field is Transaction Field
                  For Each oAvailField In mvarAvailFields
                     If oAvailField.DataField = oField.Properties("BASETABLENAME").Value & "." & oField.Name Then
                        If oAvailField.IsTran Then
                           bExportField = True
                        End If
                        Exit For
                     End If
                  Next
               End If
               
               If bExportField Then
                  If Not bDoneOne Then
                     sTxt = ""
                     bDoneOne = True
                  Else
                     sTxt = sTxt & Delimeter
                  End If
                  
                  If Not IsNull(oField.Value) Then
                     On Error Resume Next
                     Err.Clear
                     sTxt = sTxt & Format$(g_CU.getX(ExportTableName, oField.Name, oField.Value), "0.000")
                     If Err.Number <> 0 Then
                        If (oField.Type = adChar) Or (oField.Type = adLongVarChar) Or (oField.Type = adLongVarWChar) Or (oField.Type = adVarChar) Or (oField.Type = adVarWChar) Or (oField.Type = adWChar) Then
                           sTxt = sTxt & FormatExportText(oField.Value)
                        ElseIf oField.Type = adBoolean Then
                           sTxt = sTxt & IIf(oField.Value, 1, 0)
                        Else
                           sTxt = sTxt & oField.Value
                        End If
                     End If
                     On Error GoTo 0
                  Else
                     If (oField.Type = adChar) Or (oField.Type = adLongVarChar) Or (oField.Type = adLongVarWChar) Or (oField.Type = adVarChar) Or (oField.Type = adVarWChar) Or (oField.Type = adWChar) Then
                        sTxt = sTxt & FormatExportText("")
                        ElseIf oField.Type = adBoolean Then
                           sTxt = sTxt & "0"
                        Else
                        sTxt = sTxt & "" '"0"
                     End If
                  End If
               End If   'bExportField
            End If
         Next
         
         'oTS.WriteLine sTxt
         
         rs.MoveNext
         
      Loop
         
      If Len(sTxt) > 0 Then
         oTS.WriteLine sTxt
      End If
      
      oTS.Close
   End If
   
   ReleaseObject oTS
   ReleaseObject oFS
   ReleaseObject rs
   
   'MsgBox "Export completed successfully.", vbInformation
exit_function:
   ExportData = True
   Exit Function

err_handler:
   sMsg = "Unexpected error occurred: " & Err.Number & " (" & Hex(Err.Number) & "):" & vbCrLf & vbCrLf & Err.Description
   MsgBox sMsg, vbExclamation Or vbOKOnly, "Unexpected Error"
   ExportData = False
   'Resume Next
End Function

