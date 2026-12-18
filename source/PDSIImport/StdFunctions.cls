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
Option Explicit

#If False Then
   Dim value
#End If

'AS-20140430   survey import flag
Const bImportGeoPosition_Default As Boolean = True
Private bImportGeoPosition As Variant

Private mvarImportModule As WizModuleConstants
Public ImportFileName As String
Public DelimChar As String
Public LineNoHeader As Long
Public LineNoUnit As Long
Public LineNoData As Long

Public StartDepth As Double
Public StopDepth As Double
Public StepValue As Double
Public NullValue As Double
Public UsingLASFile As Boolean

Dim oFSTrace As Scripting.FileSystemObject
Dim oTSTrace As Scripting.TextStream


Private WizState As WizStateConstants
Private dblMaxDepthStored As Double

Public Enum WizModuleConstants
   wzNoModule = 0
   wzGasData
   wzDrillingData
   wzSurveyData
End Enum

Public Enum WizStateConstants
   wzNoState = 0
   wzCancel
   wzFinish
   wzBack
   wzNext
End Enum


Public Property Let WizardState(vData As WizStateConstants)
    WizState = vData
End Property
Public Property Get WizardState() As WizStateConstants
    WizardState = WizState
End Property

Public Property Let ImportModule(vData As WizModuleConstants)
    mvarImportModule = vData
End Property
Public Property Get ImportModule() As WizModuleConstants
    ImportModule = mvarImportModule
End Property


'AS-20140430
Public Property Get ImportGeoPosition() As Boolean
   If (IsEmpty(bImportGeoPosition)) Then
      ImportGeoPosition = bImportGeoPosition_Default
   Else
      ImportGeoPosition = bImportGeoPosition
   End If
End Property
Public Property Let ImportGeoPosition(value As Boolean)
   bImportGeoPosition = value
End Property
'end of AS-20140430


'Properties
'===========

Public Property Let ConnectionString(ByVal vData As String)
   g_ConnectionString = vData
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


Public Property Let SurveyID(ByVal vData As String)
    g_SurveyID = vData
End Property
Public Property Get SurveyID() As String
    SurveyID = g_SurveyID
End Property


Public Property Let SurveyTypeID(ByVal vData As String)
    g_SurveyTypeID = vData
End Property
Public Property Get SurveyTypeID() As String
    SurveyTypeID = g_SurveyTypeID
End Property


Public Property Let UserSet(ByVal vData As String)
    g_UserSet = vData
End Property
Public Property Get UserSet() As String
    UserSet = g_UserSet
End Property


Public Property Let WellName(ByVal vData As String)
    g_WellName = vData
End Property
Public Property Get WellName() As String
    WellName = g_WellName
End Property


Public Property Let UserID(ByVal vData As String)
    g_UserID = vData
End Property
Public Property Get UserID() As String
    UserID = g_UserID
End Property


Public Property Let UserName(ByVal vData As String)
    g_UserName = vData
End Property
Public Property Get UserName() As String
    UserName = g_UserName
End Property


Public Property Let Sec_Level(ByVal vData As Integer)
    g_Sec_Level = vData
End Property
Public Property Get Sec_Level() As Integer
    Sec_Level = g_Sec_Level
End Property


Public Property Let WriteOK(ByVal vData As Boolean)
    g_bWriteOK = vData
End Property
Public Property Get WriteOK() As Boolean
    WriteOK = g_bWriteOK
End Property


Public Property Let RWEB_Path(ByVal vData As String)
    g_RWEB_Path = vData
End Property
Public Property Get RWEB_Path() As String
    RWEB_Path = g_RWEB_Path
End Property


Public Property Let Report_Path(ByVal vData As String)
    g_Report_Path = vData
End Property
Public Property Get Report_Path() As String
    Report_Path = g_Report_Path
End Property


Public Sub SetHelp(szHelpPath As String)
   App.HelpFile = szHelpPath
End Sub


Public Property Let MaxDepthStored(ByVal vData As Double)
    dblMaxDepthStored = vData
End Property
Public Property Get MaxDepthStored() As Double
    MaxDepthStored = dblMaxDepthStored
End Property


'Methods
'========

Public Sub TraceMsg(szMsg As String)
Dim sTargetFolder As String   'ARS-20130628
'log will be written in common app data folder instead of installation folder
'writing to installation folder cause Access Denied error if user has no admin rights

   sTargetFolder = modSettingsFile.set_GetSpecialFolder(set_CSIDL_COMMON_APPDATA)

   Set oFSTrace = New Scripting.FileSystemObject
   Set oTSTrace = oFSTrace.OpenTextFile(sTargetFolder & "Import.log", ForAppending, True)
   oTSTrace.WriteLine szMsg
   oTSTrace.Close
   
   Set oTSTrace = Nothing
   Set oFSTrace = Nothing

End Sub


Public Sub Import(Optional ByVal WizModule As WizModuleConstants = wzNoModule)
'Dim oForm As frmExport
'Dim oFormSuite As frmExportSuite
Dim oFormFile As frmImportSelectFile
'Dim oFormSection As frmExportSection
Dim oFormFinish As frmImportFinish
Dim oFormMatch As frmImportMatch
Dim oFormPreview As frmImportPreview
Dim oFormDefn As frmImportDefinition
Dim oFormParams As frmImportAdditionalParams

'Dim WizState  As WizStateConstants

Dim lWizStep As Integer
'Dim oField As CField
Dim lRetVal As Long
Dim oldWizModule As WizModuleConstants
Dim lVar As Long
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim sMsg As String
Dim ColMapArr() As String
Dim oObj As Object
Dim oLongObj As Long
Dim oVar As Variant

Dim szSettingsApp As String


   On Error GoTo err_handler


   Set g_StdFuncs = Me
   
TraceMsg "----------------------"
TraceMsg "Starting Import Wizard " & Format$(Now, "dd-Mmm-yy HH:nn")
'If ImportModule = wzGasData Then
If WizModule = wzGasData Then
   TraceMsg "Gas Data mode"
ElseIf WizModule = wzDrillingData Then
   TraceMsg "Drilling Data mode"
ElseIf WizModule = wzSurveyData Then
   TraceMsg "Survey Data mode"
End If

   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_ConnectionString
   g_CU.Load g_ConnectionString, g_UnitStr
   
   'Implement Starting module later
   '================================
   
   Set colNames = New Collection
   Set colDesc = New Collection
   Set colFieldNames = New Collection
   Set colUnits = New Collection
   
   Set colMap = New Collection
   
   Set colSavedMNEM = New Collection
   Set colSavedUNIT = New Collection
   
   If WizModule = wzGasData Then
      szSettingsApp = "GasImport"
   ElseIf WizModule = wzDrillingData Then
      szSettingsApp = "DrillingImport"
   ElseIf WizModule = wzSurveyData Then
      szSettingsApp = "SurveyImport"
   End If
   ImportModule = WizModule


   If WizModule = wzGasData Then
      'Setup Gas Import fields
      '------------------------
      
      'LagDepthMD
      colNames.Add "Depth"
      colFieldNames.Add "LagDepthMD"
      'TotalGas
      colNames.Add "Total Gas"
      colFieldNames.Add "TotalGas"
      'C1
      colNames.Add "C1"
      colFieldNames.Add "C1"
      'C2
      colNames.Add "C2"
      colFieldNames.Add "C2"
      'C3
      colNames.Add "C3"
      colFieldNames.Add "C3"
      'iC4
      colNames.Add "iC4"
      colFieldNames.Add "iC4"
      'nC4
      colNames.Add "nC4"
      colFieldNames.Add "nC4"
      'iC5
      colNames.Add "iC5"
      colFieldNames.Add "iC5"
      'nC5
      colNames.Add "nC5"
      colFieldNames.Add "nC5"
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      colNames.Add "Total Gas In"
      colFieldNames.Add "TotalGasIn"
      'C1
      colNames.Add "C1 In"
      colFieldNames.Add "C1In"
      'C2
      colNames.Add "C2 In"
      colFieldNames.Add "C2In"
      'C3
      colNames.Add "C3 In"
      colFieldNames.Add "C3In"
      'iC4
      colNames.Add "iC4 In"
      colFieldNames.Add "iC4In"
      'nC4
      colNames.Add "nC4 In"
      colFieldNames.Add "nC4In"
      'iC5
      colNames.Add "iC5 In"
      colFieldNames.Add "iC5In"
      'nC5
      colNames.Add "nC5 In"
      colFieldNames.Add "nC5In"
      
      
      colNames.Add "Total Gas Net"
      colFieldNames.Add "TotalGasNet"
      'C1
      colNames.Add "C1 Net"
      colFieldNames.Add "C1Net"
      'C2
      colNames.Add "C2 Net"
      colFieldNames.Add "C2Net"
      'C3
      colNames.Add "C3 Net"
      colFieldNames.Add "C3Net"
      'iC4
      colNames.Add "iC4 Net"
      colFieldNames.Add "iC4Net"
      'nC4
      colNames.Add "nC4 Net"
      colFieldNames.Add "nC4Net"
      'iC5
      colNames.Add "iC5 Net"
      colFieldNames.Add "iC5Net"
      
      colNames.Add "nC5 Net"
      colFieldNames.Add "nC5Net"
      '==========================================================
      
      
      'ARS-20120625 Gas Data mod (add CO2 and H2S)
      colNames.Add "CO2"
      colFieldNames.Add "CO2"
      
      colNames.Add "H2S"
      colFieldNames.Add "H2S"
      'end of ARS-20120625 Gas Data mod (add CO2 and H2S)
      
      '==========================================================
      'YFC20250929 Penambahan Field From Source UnOrganic
      '==========================================================
      'He
      colNames.Add "Helium"
      colFieldNames.Add "He"
      
      'H2
      colNames.Add "H2"
      colFieldNames.Add "H2"
      
      'Argon
      colNames.Add "Argon"
      colFieldNames.Add "Argon"
      
      'O2
      colNames.Add "O2"
      colFieldNames.Add "O2"
      
      'N2
      colNames.Add "N2"
      colFieldNames.Add "N2"
      '==========================================================
      
      
      For lVar = 1 To colFieldNames.Count
         colUnits.Add g_CU.Label("tblMLGasData", colFieldNames(lVar))
         colDesc.Add colNames(lVar) & " (" & colUnits(lVar) & ")"
         colMap.Add -1
      Next
      
      'Get last depth processed
      '-------------------------
      dblMaxDepthStored = 0
      Set oRS = New ADODB.Recordset
      sSQL = "SELECT MAX(LagDepthMD) FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
      RWEB_Open
      'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      oRS.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
      If oRS.State = adStateOpen Then
         If Not oRS.EOF Then
            If Not IsNull(oRS.Fields(0).value) Then
               dblMaxDepthStored = Format(g_CU.getX("tblMLGasData", "LagDepthMD", oRS.Fields(0).value), "0.000")
            End If
         End If
      End If
      RWEB_Close
      
      
   ElseIf WizModule = wzDrillingData Then
   
      'Setup Drilling Data Import fields
      '----------------------------------
      
      'DepthMD
      colNames.Add "Depth"
      colFieldNames.Add "DepthMD"
      'ROP
      colNames.Add "ROP"
      colFieldNames.Add "ROP"
      'Torque
      colNames.Add "Torque"
      colFieldNames.Add "Torque"
      'WOB
      colNames.Add "WOB"
      colFieldNames.Add "WOB"
      'MWIn
      colNames.Add "MW In"
      colFieldNames.Add "MWIn"
      'MWOut
      colNames.Add "MW Out"
      colFieldNames.Add "MWOut"
      'TempIn
      colNames.Add "Temp In"
      colFieldNames.Add "TempIn"
      'TempOut
      colNames.Add "Temp Out"
      colFieldNames.Add "TempOut"
      'Dxc
      colNames.Add "Dxc"
      colFieldNames.Add "Dxc"
      'RPM
      colNames.Add "RPM"
      colFieldNames.Add "RPM"
      'SPP
      colNames.Add "SPP"
      colFieldNames.Add "SPP"
      'FlowRate
      colNames.Add "FlowRate"
      colFieldNames.Add "FlowRate"
      'RotatingHrs
      colNames.Add "RotatingHrs"
      colFieldNames.Add "RotatingHrs"
      'DrillHrs
      colNames.Add "DrillHrs"
      colFieldNames.Add "DrillHrs"
      'Bitm
      colNames.Add "Bitm"
      colFieldNames.Add "Bitm"
      'BitRevs
      colNames.Add "BitRevs"
      colFieldNames.Add "BitRevs"
      'PVT
      colNames.Add "PVT"
      colFieldNames.Add "PVT"
      
      For lVar = 1 To colFieldNames.Count
         On Error Resume Next
         colUnits.Add g_CU.Label("tblMLData", colFieldNames(lVar))
         
         Debug.Print colFieldNames(lVar) & " - " & colUnits(lVar)
         
         On Error GoTo err_handler
         If colUnits.Count <> lVar Then
            colUnits.Add ""
         End If
         If colUnits(lVar) <> "" And colUnits(lVar) <> "unitless" Then
            colDesc.Add colNames(lVar) & " (" & colUnits(lVar) & ")"
         Else
            colDesc.Add colNames(lVar)
         End If
         colMap.Add -1
      Next
      
      'Get last depth processed
      '-------------------------
      dblMaxDepthStored = 0
      Set oRS = New ADODB.Recordset
      sSQL = "SELECT MAX(DepthMD) FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
      RWEB_Open
      'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      oRS.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
      If oRS.State = adStateOpen Then
         If Not oRS.EOF Then
            If Not IsNull(oRS.Fields(0).value) Then
               dblMaxDepthStored = Format(g_CU.getX("tblMLData", "DepthMD", oRS.Fields(0).value), "0.000")
            End If
         End If
      End If
      RWEB_Close
       
   ElseIf WizModule = wzSurveyData Then
      'Setup Survey Import fields
      '---------------------------
      
      
      colNames.Add "Comments"
      colFieldNames.Add "Comments"
      
      colNames.Add "Measured Depth"
      colFieldNames.Add "Survey_Depth"
      
      colNames.Add "Inclination"
      colFieldNames.Add "Inclination"
      
      colNames.Add "Azimuth"
      colFieldNames.Add "Azimuth"
      
      colNames.Add "TVDRT"
      colFieldNames.Add "TVDRT"
      
      colNames.Add "TVDSS"
      colFieldNames.Add "TVDSS"
      
      colNames.Add "Vertical Section"
      colFieldNames.Add "Vert_Section"
      
      colNames.Add "North/South"
      colFieldNames.Add "Local_Y"
      
      colNames.Add "East/West"
      colFieldNames.Add "Local_X"
      
      colNames.Add "DLS"
      colFieldNames.Add "DLS"
      
      colNames.Add "Build Rate"
      colFieldNames.Add "Build_Rate"
      
      colNames.Add "Walk Rate"
      colFieldNames.Add "Walk_Rate"
      
      colNames.Add "Northing"
      colFieldNames.Add "UTM_Y"
      
      colNames.Add "Easting"
      colFieldNames.Add "UTM_X"
      
      'AS-20140430 add fields for Survey
      If (ImportGeoPosition) Then
      
         colNames.Add "Lat. Degree"
         colFieldNames.Add "Lat_Deg"
         
         colNames.Add "Lat. Minute"
         colFieldNames.Add "Lat_Min"
         
         colNames.Add "Lat. Second"
         colFieldNames.Add "Lat_Sec"
         
         colNames.Add "Lat. Hemisphere"
         colFieldNames.Add "Lat_Hemi"
         
         colNames.Add "Long. Degree"
         colFieldNames.Add "Long_Deg"
         
         colNames.Add "Long. Minute"
         colFieldNames.Add "Long_Min"
         
         colNames.Add "Long. Second"
         colFieldNames.Add "Long_Sec"
         
         colNames.Add "Long. Hemisphere"
         colFieldNames.Add "Long_Hemi"
         
      End If
      'end of AS-20140430 add fields for Survey
      
      For lVar = 1 To colFieldNames.Count
         On Error Resume Next
         If (colNames(lVar) = "Easting") Or (colNames(lVar) = "Northing") Then
            colUnits.Add "m"
         Else
            colUnits.Add g_CU.Label("Dir_Survey_Station", colFieldNames(lVar))
            On Error GoTo err_handler
            If colUnits.Count <> lVar Then
               colUnits.Add ""
            End If
         End If
         
         If colUnits(lVar) <> "" And colUnits(lVar) <> "unitless" Then
            colDesc.Add colNames(lVar) & " (" & colUnits(lVar) & ")"
         Else
            colDesc.Add colNames(lVar)
         End If
         colMap.Add -1
      Next
      
      'Get last depth processed
      '-------------------------
      dblMaxDepthStored = 0
      Set oRS = New ADODB.Recordset
      sSQL = "SELECT MAX(Survey_Depth) FROM Dir_Survey_Station WHERE Dir_Survey_ID=" & SqlChar(g_SurveyID)
      RWEB_Open
      'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
      oRS.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
      If oRS.State = adStateOpen Then
         If Not oRS.EOF Then
            If Not IsNull(oRS.Fields(0).value) Then
               dblMaxDepthStored = Format(g_CU.getX("Dir_Survey_Station", "Survey_Depth", oRS.Fields(0).value), "0.000")
            End If
         End If
      End If
      RWEB_Close
   End If
   
   
   'Read settings
   '--------------
TraceMsg "Read saved settings"
   OpenSettingsRS
   
   sMsg = GetSettingFromRS(szSettingsApp, "Map", "ColMapping", "")
   If sMsg <> "" Then
      Set colMap = New Collection
TraceMsg "ColMapping: " & sMsg
      
      ColMapArr = Split(sMsg, ",")
      For lVar = 0 To UBound(ColMapArr)
         colMap.Add ColMapArr(lVar)
      Next
   End If
   
   Do While colMap.Count < colNames.Count
      colMap.Add -1
   Loop
   
   sMsg = "Start"
   lVar = 0
   Do While sMsg <> "xx"
      lVar = lVar + 1
      sMsg = GetSettingFromRS(szSettingsApp, "Map", "ColMNEM" & Format$(lVar, "00"), "xx")
      If sMsg <> "xx" Then
         colSavedMNEM.Add sMsg
TraceMsg "ColMNEM" & Format$(lVar, "00") & ": " & sMsg
      End If
   Loop
            
   Set colSavedUNIT = GetUnitFromRS(szSettingsApp, "Map", "ColUNIT")
   Set colSavedUNITMatch = GetUnitFromRS(szSettingsApp, "Map", "ColMatchUNIT")
   
   sMsg = GetSettingFromRS(szSettingsApp, "Map", "DelimChar", Chr$(9))
   DelimChar = sMsg
   TraceMsg "DelimChar: " & DelimChar
   
   sMsg = GetSettingFromRS(szSettingsApp, "Map", "LineNoHeader", "1")
   If Not IsNumeric(sMsg) Then
      LineNoHeader = 1
   Else
      LineNoHeader = CLng(sMsg)
   End If
TraceMsg "LineNoHeader: " & LineNoHeader
   
   sMsg = GetSettingFromRS(szSettingsApp, "Map", "LineNoUnit", "2")
   If Not IsNumeric(sMsg) Then
      LineNoUnit = 2
   Else
      LineNoUnit = CLng(sMsg)
   End If
TraceMsg "LineNoUnit: " & LineNoUnit
   
   sMsg = GetSettingFromRS(szSettingsApp, "Map", "LineNoData", "3")
   If Not IsNumeric(sMsg) Then
      LineNoData = 3
   Else
      LineNoData = CLng(sMsg)
   End If
   
   CloseSettingsRS
   
TraceMsg "LineNoData: " & LineNoData
   
   
   
   'If WizModule = wzNoModule Then
      lWizStep = 1
      WizState = wzNoState
   'Else
   '   ExportModule = WizModule
   '   WizState = wzNext
   '   lWizStep = 2
   'End If
   
'   ExportSingleRow = False
   
   Do While WizState <> wzFinish And WizState <> wzCancel
TraceMsg "lWizStep" & lWizStep
      Select Case lWizStep
         
         Case 1   'Select File
            'oldWizModule = ExportModule
TraceMsg "--Select File"
            Set oFormFile = New frmImportSelectFile
            Set oFormFile.StdFuncs = Me

            oFormFile.Show vbModal ', Me
            WizState = oFormFile.State
            'sLogRunID = oFormSuite.LoggingRunID

            'Grab selected parameters
            'If WizState = wzNext Then
            '   ExportFileName = oFormFile.ExportFileName
            'End If
            ReleaseObject oFormFile
            
            If WizState = wzNext Then
TraceMsg "--File[" & ImportFileName & "]"
               UsingLASFile = DetectLASFile(ImportFileName)
TraceMsg "--UsingLASFile=" & CStr(UsingLASFile)
               
               If UsingLASFile Then
                  
                  If (WizModule = wzGasData) Or (WizModule = wzDrillingData) Then
                  
                     'Potential gap in file
                     Err.Raise 5
                     If dblMaxDepthStored > 0 Then
                        sMsg = ""
                        If StartDepth < StopDepth Then
                           If StartDepth > (dblMaxDepthStored + StepValue) Then
                              sMsg = "Potential Gap in import data found." & vbCrLf & vbCrLf
                              sMsg = sMsg & "Last depth processed:  " & Format$(dblMaxDepthStored, "0.00") & vbCrLf
                              sMsg = sMsg & "Starting import depth:  " & Format$(StartDepth, "0.00")
                           End If
                        Else
                           If StopDepth > (dblMaxDepthStored + StepValue) Then
                              sMsg = "Potential Gap in import data found." & vbCrLf & vbCrLf
                              sMsg = sMsg & "Last depth processed:  " & Format$(dblMaxDepthStored, "0.00") & vbCrLf
                              sMsg = sMsg & "Starting import depth:  " & Format$(StopDepth, "0.00")
                           End If
                        End If
                        
                        If sMsg <> "" Then
                           sMsg = sMsg & vbCrLf & vbCrLf & "Do you want to continue the Import?"
                           If MsgBox(sMsg, vbYesNo + vbQuestion, "Import Depth Check") = vbNo Then
                              WizState = wzCancel
                           End If
                        End If
   
                     End If
                  End If   'If (WizModule = wzGasData) Or (WizModule = wzDrillingData) Then
               End If   'If UsingLASFile Then

'               If Not bLASFile Then
'                  WizState = wzNoState
'               End If
            End If
            
         Case 2   'Preview Text File
            If Not UsingLASFile Then
TraceMsg "--Preview Text File"
               Set oFormPreview = New frmImportPreview
               Set oFormPreview.StdFuncs = Me
   
               oFormPreview.Show vbModal ', Me
               WizState = oFormPreview.State
               ReleaseObject oFormPreview
            End If
            
         Case 3   'Text File Definition
            If Not UsingLASFile Then
TraceMsg "--Data layout"
               Set oFormDefn = New frmImportDefinition
               Set oFormDefn.StdFuncs = Me
   
               oFormDefn.Show vbModal ', Me
               WizState = oFormDefn.State
               ReleaseObject oFormDefn
            End If
     
         Case 6   'Data matching
TraceMsg "--Data matching"
            Set oFormMatch = New frmImportMatch
            Set oFormMatch.StdFuncs = Me

            oFormMatch.Show vbModal ', Me
            WizState = oFormMatch.State
            'sLogRunID = oFormSuite.LoggingRunID

            'Grab selected parameters
            'If WizState = wzNext Then
            '   ExportFileName = oFormFile.ExportFileName
            'End If
            ReleaseObject oFormMatch
         
         Case 8   'Additional Parameters
            If WizModule = wzSurveyData Then
               Set oFormParams = New frmImportAdditionalParams
               Set oFormParams.StdFuncs = Me
   
               oFormParams.Show vbModal ', Me
               WizState = oFormParams.State
            End If
            ReleaseObject oFormParams
         
         Case 10   'Finish
TraceMsg "--Finish"
            Set oFormFinish = New frmImportFinish
            Set oFormFinish.StdFuncs = Me

            oFormFinish.Show vbModal ', Me
            If WizState <> wzCancel Then
               WizState = oFormFinish.State
            End If
            'sLogRunID = oFormSuite.LoggingRunID
            ReleaseObject oFormFinish

         
         Case Else
            If lWizStep > 10 Then
               MsgBox "Whoops! - " & lWizStep
               WizState = wzCancel
            End If
      End Select
   
      'DoEvents
   
      If WizState = wzBack Then
         lWizStep = lWizStep - 1
      ElseIf WizState = wzNext Then
         lWizStep = lWizStep + 1
      End If
   
      If WizState = wzFinish Then
 TraceMsg "Write settings"
        
         'Write to Settings file
         OpenSettingsRS
         
         sMsg = colMap(1)
         For lVar = 2 To colMap.Count
            sMsg = sMsg & "," & colMap(lVar)
         Next
         
         UpdateSettingInRS szSettingsApp, "Map", "ColMapping", sMsg
         
         For lVar = 1 To colCurveMNEM.Count
            UpdateSettingInRS szSettingsApp, "Map", "ColMNEM" & Format$(lVar, "00"), colCurveMNEM(lVar)
         Next
         
         For lVar = 1 To colCurveUNIT.Count
            UpdateSettingInRS szSettingsApp, "Map", "ColUNIT" & Format$(lVar, "00"), colCurveUNIT(lVar)
         Next
         
         For lVar = 1 To colSavedUNITMatch.Count
            UpdateSettingInRS szSettingsApp, "Map", "ColMatchUNIT" & Format$(lVar, "00"), colSavedUNITMatch(lVar)
         Next
         
         UpdateSettingInRS szSettingsApp, "Map", "DelimChar", DelimChar
         UpdateSettingInRS szSettingsApp, "Map", "LineNoHeader", CStr(LineNoHeader)
         UpdateSettingInRS szSettingsApp, "Map", "LineNoUnit", CStr(LineNoUnit)
         UpdateSettingInRS szSettingsApp, "Map", "LineNoData", CStr(LineNoData)
         
         SaveSettingsRS
         CloseSettingsRS
         
         'Import the stuff.....
'         If ImportData Then
'
'            If ExportOpenFile Then
'               On Error Resume Next
'               On Error GoTo 0
'               lRetVal = ShellExecute(0&, vbNullString, ExportFileName, vbNullString, "", SW_SHOWNORMAL)
'               On Error GoTo 0
'            Else
'               MsgBox "Import Finished", vbInformation
'            End If
'         Else
'            WizState = wzNoState
'         End If
'         ImportGasData
         MsgBox "Import Finished", vbInformation
TraceMsg "Import Complete"
      End If
   Loop
   
exit_sub:
   CloseSettingsRS
   ReleaseObject oRS
   RWEB_Close
TraceMsg "Import Wizard unloading"
  Exit Sub
   
err_handler:
   sMsg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.EXEName & "\StdFunctions.Import()" & ": " & Err.Description
   MsgBox sMsg, vbOKOnly, "Unexpected Error"
   'LogError Err.Number, Err.Description, App.EXEName & "\StdFunctions.Import()"
   Resume exit_sub
Resume
End Sub


Private Sub Class_Initialize()
'   Set cn = New ADODB.Connection
End Sub


Private Sub Class_Terminate()
'   Set mvarAvailFields = Nothing
'   Set mvarExportFields = Nothing
   
'   If Not (cn Is Nothing) Then
'      If cn.State <> adStateClosed Then
'         cn.Close
'      End If
'      Set cn = Nothing
'   End If
End Sub


'Private Function ImportData() As Boolean
'Dim rs As ADODB.Recordset
'Dim sSQL As String
'Dim lVar As Long
'Dim sTxt As String
'Dim oField As ADODB.Field
'Dim bDoneOne As Boolean
'Dim sDelim As String
'Dim oFS As Scripting.FileSystemObject
'Dim oTS As Scripting.TextStream
'Dim nExportFields As Long
''Dim oAvailField As CField
'Dim sMsg As String
'
'Dim sIDField As String
'Dim sLastIDField As String
'Dim bProcessTranOnly As Boolean
'Dim bExportField As Boolean
'Dim sDepthFld As String
'Dim iOfs As Long
'Dim sngDepthFrom As Single
'Dim sngDepthTo As Single
'
'   sDepthFld = ExportDepthField
'   iOfs = InStr(1, sDepthFld, ".")
'   If iOfs > 0 Then
'      sDepthFld = Mid$(sDepthFld, iOfs + 1)
'   End If
'
'   sngDepthFrom = Format(g_CU.storeY(ExportTableName, sDepthFld, ExportDepthFrom), "0.000")
'   sngDepthTo = Format(g_CU.storeY(ExportTableName, sDepthFld, ExportDepthTo), "0.000")
'
'   On Error GoTo err_handler
'
'   sSQL = "SELECT " & ExportTableName & "." & ExportTableIDField  '& ExportDepthField     'cboDepthColumn.Text
'
'   nExportFields = mvarExportFields.Count
'   For lVar = 1 To nExportFields
'      'If lVar <> 1 Then
''         sSQL = sSQL & "," & mvarAvailFields(mvarExportFields(lVar)).DataField
'      'Else
'      '   sSQL = sSQL & mvarAvailFields(mvarExportFields(lVar)).DataField
'      'End If
'   Next lVar
'
'   'sSQL = sSQL & " FROM " & ExportTableName
'   sSQL = sSQL & " FROM " & ExportTableFromClause
'   If Trim$(ExportKeyField) <> "" And Trim$(CStr(ExportKeyValue)) <> "" Then
'      sSQL = sSQL & " WHERE " & ExportTableName & "." & ExportKeyField & "=" & SqlChar(ExportKeyValue)
'      If Trim$(ExportAdditionalWhere) <> "" Then
'         sSQL = sSQL & " AND " & ExportAdditionalWhere
'      End If
'      If ExportDepthFrom > 0 Then
'         sSQL = sSQL & " AND " & ExportDepthField & " >= " & sngDepthFrom
'      End If
'      If ExportDepthTo > 0 Then
'         sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
'      End If
'   Else
'      If Trim$(ExportAdditionalWhere) <> "" Then
'         sSQL = sSQL & " WHERE " & ExportAdditionalWhere
'         If ExportDepthFrom > 0 Then
'            sSQL = sSQL & " AND " & ExportDepthField & " >= " & sngDepthFrom
'         End If
'         If ExportDepthTo > 0 Then
'            sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
'         End If
'      Else
'         If ExportDepthFrom > 0 Then
'            sSQL = sSQL & " WHERE " & ExportDepthField & " >= " & sngDepthFrom
'            If ExportDepthTo > 0 Then
'               sSQL = sSQL & " AND " & ExportDepthField & " <= " & sngDepthTo
'            End If
'         Else
'            If ExportDepthTo > 0 Then
'               sSQL = sSQL & " WHERE " & ExportDepthField & " <= " & sngDepthTo
'            End If
'         End If
'      End If
'   End If
'   sSQL = sSQL & " ORDER BY " & ExportDepthField 'cboDepthColumn.Text
'   If Len(ExportAdditionalOrderField) > 0 Then
'      sSQL = sSQL & "," & ExportAdditionalOrderField
'   End If
'
'   Set rs = New ADODB.Recordset
'   rs.CursorLocation = adUseClient
'   RWEB_Open
'   'rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
'   rs.Open sSQL, g_Conn, adOpenKeyset, adLockBatchOptimistic, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'   If Not rs.EOF Then
'
'      Set oFS = New Scripting.FileSystemObject
'      Set oTS = oFS.CreateTextFile(ImportFileName, True)
'
'      'Header
'      '-------
'      If ExportHeader Then
'         bDoneOne = False
'         'For Each oField In rs.Fields
'         'For Each oAvailField In mvarAvailFields
'         nExportFields = mvarExportFields.Count
'         For lVar = 1 To nExportFields
'            If Not bDoneOne Then
'               sTxt = ""
'               bDoneOne = True
'            Else
'               sTxt = sTxt & Delimeter
'            End If
'
''            sTxt = sTxt & FormatExportText(mvarAvailFields(mvarExportFields(lVar)).DisplayName)
'         Next lVar   'Next
'         oTS.WriteLine sTxt
'      End If
'
'      'Units
'      '-------
'      If ExportUnits Then
'         bDoneOne = False
'         For Each oField In rs.Fields
'            If oField.Name <> ExportTableIDField Then
'               If Not bDoneOne Then
'                  sTxt = ""
'                  bDoneOne = True
'               Else
'                  sTxt = sTxt & Delimeter
'               End If
'
'               On Error Resume Next
'               Err.Clear
'               sTxt = sTxt & FormatExportText(g_CU.Label(ExportTableName, oField.Name))
'               If Err.Number <> 0 Then
'                  sTxt = sTxt & FormatExportText("")
'               End If
'               On Error GoTo 0
'            End If
'         Next
'         oTS.WriteLine sTxt
'      End If
'
'      'Data
'      '-----
'
'      sTxt = ""
'      sIDField = ""
'      sLastIDField = "<<>>"
'
'      bDoneOne = False
'      Do While Not rs.EOF
'         For Each oField In rs.Fields
'
'            If oField.Name = ExportTableIDField Then
'               sIDField = oField.Value
'               If sIDField <> sLastIDField Then
'                  If Len(sTxt) <> 0 Then
'                     oTS.WriteLine sTxt
'                  End If
'                  sTxt = ""
'
'                  If ExportSingleRow Then
'                     sLastIDField = sIDField    'This facility keeps all data on one line
'                  End If
'
'                  bProcessTranOnly = False
'                  bDoneOne = False
'               Else
'                  bProcessTranOnly = True
'               End If
'
'            Else
'               bExportField = False
'
'               If Not bProcessTranOnly Then
'                  bExportField = True
'               Else
'                  'Check if field is Transaction Field
''                  For Each oAvailField In mvarAvailFields
''                     If oAvailField.DataField = oField.Properties("BASETABLENAME").Value & "." & oField.Name Then
''                        If oAvailField.IsTran Then
''                           bExportField = True
''                        End If
''                        Exit For
''                     End If
''                  Next
'               End If
'
'               If bExportField Then
'                  If Not bDoneOne Then
'                     sTxt = ""
'                     bDoneOne = True
'                  Else
'                     sTxt = sTxt & Delimeter
'                  End If
'
'                  If Not IsNull(oField.Value) Then
'                     On Error Resume Next
'                     Err.Clear
'                     sTxt = sTxt & Format$(g_CU.getX(ExportTableName, oField.Name, oField.Value), "0.000")
'                     If Err.Number <> 0 Then
'                        If (oField.Type = adChar) Or (oField.Type = adLongVarChar) Or (oField.Type = adLongVarWChar) Or (oField.Type = adVarChar) Or (oField.Type = adVarWChar) Or (oField.Type = adWChar) Then
'                           sTxt = sTxt & FormatExportText(oField.Value)
'                        ElseIf oField.Type = adBoolean Then
'                           sTxt = sTxt & IIf(oField.Value, 1, 0)
'                        Else
'                           sTxt = sTxt & oField.Value
'                        End If
'                     End If
'                     On Error GoTo 0
'                  Else
'                     If (oField.Type = adChar) Or (oField.Type = adLongVarChar) Or (oField.Type = adLongVarWChar) Or (oField.Type = adVarChar) Or (oField.Type = adVarWChar) Or (oField.Type = adWChar) Then
'                        sTxt = sTxt & FormatExportText("")
'                        ElseIf oField.Type = adBoolean Then
'                           sTxt = sTxt & "0"
'                        Else
'                        sTxt = sTxt & "" '"0"
'                     End If
'                  End If
'               End If   'bExportField
'            End If
'         Next
'
'         'oTS.WriteLine sTxt
'
'         rs.MoveNext
'
'      Loop
'
'      If Len(sTxt) > 0 Then
'         oTS.WriteLine sTxt
'      End If
'
'      oTS.Close
'   End If
'
'   ReleaseObject oTS
'   ReleaseObject oFS
'   ReleaseObject rs
'
'   'MsgBox "Export completed successfully.", vbInformation
'exit_function:
'   ImportData = True
'   Exit Function
'
'err_handler:
'   sMsg = "Unexpected error occurred: " & Err.Number & " (" & Hex(Err.Number) & "):" & vbCrLf & vbCrLf & Err.Description
'   MsgBox sMsg, vbExclamation Or vbOKOnly, "Unexpected Error"
'   ImportData = False
'   'Resume Next
'End Function


