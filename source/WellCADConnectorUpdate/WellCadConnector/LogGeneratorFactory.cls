VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LogManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

#Const Development = 0

Private frm As Dialog

Public Enum DepthType
    TVD
    MD
End Enum

'Constants
Private Const WellCadLogFileExtension As String = ".WCL"
Private Const WellCadTemplateExtension As String = ".WDT"

Private Const LogTitleCount As Integer = 14

'Constants for log titles - they are mentioned in Wellcad MOU.doc
Private Const LogTitleFormationTops As String = "FORMATION TOPS"            'See Section 3.4
Private Const LogTitleLessonsLearnt As String = "LESSONS LEARNT"            'See Section 3.5
Private Const LogTitleBitData As String = "BITDATA"                         'See Section 3.6.1
Private Const LogTitleCasingData As String = "CASINGDATA"                   'See Section 3.6.2
Private Const LogTitlePlugsData As String = "PLUGDATA"                      'See Section 3.6.3
Private Const LogTitleCuttingsLithology As String = "CUTTINGS LITHOLOGY"    'See Section 3.7
Private Const LogTitleCalcimetry As String = "CALCIMETRY"
Private Const LogTitleSurveys As String = "SURVEYS"
Private Const LogTitleTotalGas As String = "TOTAL GAS"
Private Const LogTitleGasC1 As String = "GASC1"
Private Const LogTitleIntervals As String = "INTERVALS"
Private Const LogTitleMudData As String = "MUDDATA"
Private Const LogTitleShows As String = "6AM SHOWS"
Private Const LogTitleAlkanes As String = "C1-C5 ALKANES"
Private Const LogTitleAzimuth As String = "AZIMUTH"
Private Const LogTitleInclination As String = "INCLINATION"
Private Const LogTitleEasting As String = "EASTING"
Private Const LogTitleNorthing As String = "NORTHING"
Private Const LogTitleEngineeringLog As String = "WELL"

'Private Const LogTitleChloridesOrCaCl2 As String = "Chlorides/WP CaCl2"
Private Const LogTitleChlorides As String = "CHLORIDES"
Private Const LogTitleKCl As String = "KCL"
Private Const LogTitleViscosity As String = "VISCOSITY"
Private Const LogTitleSolids As String = "SOLIDS"
Private Const LogTitleFluidLoss As String = "FLUID LOSS"
Private Const LogTitleMudWeight As String = "MUD WEIGHT"
Private Const LogTitlePH As String = "PH"
Private Const LogTitlePVYPRatio As String = "PV/YP"
Private Const LogTitleElectricalStability = "ELECTRICAL STABILITY"
Private Const LogTitleWaterPhaseSal = "WATER PHASE SAL"
Private Const LogTitleWPCaCl2 = "WP CACL2"

'Add Oleh Yadi
'20110319
'-------------------------------------------
Private Const LogTitleROP = "ROP"
Private Const LogTitleWOB = "WOB"
Private Const LogTitleC1 = "C1"
Private Const LogTitleC2 = "C2"
Private Const LogTitleC3 = "C3"
Private Const LogTitleiC4 = "IC4"
Private Const LogTitlenC4 = "NC4"
Private Const LogTitleiC5 = "IC5"
Private Const LogTitlenC5 = "NC5"
'-------------------------------------------

'Add Oleh Yadi
'20120504
'-------------------------------------------
Private Const LogTitleTorque = "TORQUE"
Private Const LogTitleOilShows = "OIL SHOWS"
Private Const LogTitleCores = "CORES"
Private Const LogTitleTotalGas2 = "TOTAL GAS 2"
'-------------------------------------------

'Add Oleh Yadi
'20120613
Private Const LogTitleModifier = "MODIFIERS"


Private blnAppClosed As Boolean


'Number will be added to all error number
'TODO: define correctly
Private Const ErrorNumberOffset As Long = 10000

#If Development Then

'WellCad application instance
Private objApp As WellCAD.Application

'WellCad's BoreHole instance
Private objBoreHole As WellCAD.BoreHole

#Else

Private objApp As Object
Private objBoreHole As Object

#End If

Private blnIsTemplate As Boolean

'Represents all available Log titles
Private strLogTitles(1 To LogTitleCount) As String

Private strConnectionString As String
Private intUserSetId As Integer

Public Event ProgressChanged(ByVal Sender As Object, ByVal Progress As Integer)

'

'Abstract   : Constructor
Private Sub Class_Initialize()
    
    On Error GoTo ErrorHandler
    
    Dim intRetry As Integer
    
    Set objApp = CreateObject("WellCAD.Application") ' New WellCAD.Application
    
    strLogTitles(1) = LogTitleFormationTops
    strLogTitles(2) = LogTitleLessonsLearnt
    strLogTitles(3) = LogTitleBitData
    strLogTitles(4) = LogTitleCasingData
    strLogTitles(5) = LogTitlePlugsData
    strLogTitles(6) = LogTitleCuttingsLithology
    strLogTitles(7) = LogTitleCalcimetry
    strLogTitles(8) = LogTitleSurveys
    strLogTitles(9) = LogTitleTotalGas
    strLogTitles(10) = LogTitleGasC1
    strLogTitles(11) = LogTitleIntervals
    strLogTitles(12) = LogTitleMudData
    strLogTitles(13) = LogTitleShows
    strLogTitles(14) = LogTitleModifier
    
    Exit Sub
    
ErrorHandler:
    
    If Err.Number = 430 Then 'Type library is not registered
        Err.Raise ErrorNumberOffset + Err.Number, "LogManager", "WellCAD.Application could not be instantiated."
'        If intRetry = 0 Then
'            intRetry = intRetry + 1
'            On Error GoTo ErrorHandler
'            Dim obj As Object
'            Set obj = CreateObject("WellCAD.Application")
'            Set obj = Nothing
'            Resume
'        Else
'
'        End If
'
'        intRetry = intRetry + 1
    End If
    
End Sub

Public Sub CloseApp()
    blnAppClosed = True
End Sub

'Abstract   : Class initialization - should be called before all other methods.
Public Sub Init(ByVal ConnectionString As String, Optional ByVal UnitSystem = "", Optional ByVal UserSetId As Integer = 1)

    strConnectionString = ConnectionString
    intUserSetId = UserSetId
    
    'Load configuration
    Config.Load
    
    'Load unit converter
    UnitUtil.Init ConnectionString, UnitSystem
    
End Sub

Public Property Get ConnectionString() As String
    ConnectionString = strConnectionString
End Property

'Abstract   : Generate WellCad's log using a template for selected Hole
Public Sub GenerateLog( _
    ByVal TemplateFilePath As String, _
    ByVal HoleId As String, _
    ByVal OutputFilePath As String, _
    Optional ByVal DepthType As DepthType = TVD, _
    Optional ByVal LASFilePath As String = "" _
    )
    
    If objApp Is Nothing Then
        Class_Initialize
    End If
    
    'Pass 1
    If Trim$(TemplateFilePath) = "" Then
        Err.Raise ErrorNumberOffset + 10, "LogGeneratorFactory", "TemplateFilePath cannot be empty."
    End If
    
    'Pass 2
    If Dir(TemplateFilePath) = "" Then
        Err.Raise ErrorNumberOffset + 20, "LogGeneratorFactory", "File does not exist."
    End If
    
    'Pass 3
    Dim blnUseLasFile As Boolean
    If LASFilePath <> "" Then
        If Dir(LASFilePath) = "" Then
            Err.Raise ErrorNumberOffset + 30, "LogGeneratorFactory", "LAS file does not exist."
        End If
        blnUseLasFile = True
    End If
    
    On Error GoTo ErrorHandler
    
    'Load template
'    TemplateFilePath = Trim$(TemplateFilePath)
'    Dim blnNewDocument As Boolean
'    blnNewDocument = UCase$(Right$(TemplateFilePath, 4)) = ".WDT"
    
    If Config.NewDocument Then
        Set objBoreHole = objApp.NewBorehole(TemplateFilePath)
    Else
        Set objBoreHole = objApp.OpenBorehole(TemplateFilePath)
    End If
    
    objApp.ShowWindow
    
    'Iterate through log and populate with R-WEB's data
    Dim intLogCount As Integer
    intLogCount = objBoreHole.NbOfLogs
    
#If Development Then
    Dim objLog As WellCAD.Log
#Else
    Dim objLog As Object
#End If
    
    Dim objLogGenerator As ILogGenerator
    Dim objConnection As ADODB.Connection
    Dim i As Integer, strLogName As String
    
    'Open Connection
    Set objConnection = New ADODB.Connection
    objConnection.ConnectionString = strConnectionString
    objConnection.Open
 
    'Save the template as
    'objBoreHole.SaveAs OutputFilePath
    
    Dim intProcessCount As Integer
    intProcessCount = intLogCount + 1 'Plus header
    Dim intIncrement As Integer
    intIncrement = CInt(90# / CDbl(intProcessCount))
                    
    'Generate header
    GenerateHeader objBoreHole.Header, objConnection, HoleId
    
    Dim intTotalProgress
    intTotalProgress = intTotalProgress + intIncrement
    RaiseEvent ProgressChanged(Me, intTotalProgress)
    
    'Iterate through logs in document
    For i = 0 To intLogCount - 1
        
        'Get reference to log object
        Set objLog = objBoreHole.Log(i)
        
        'Create LogGenerator of this type and generate log
        Debug.Print objLog.Name
        strLogName = UCase$(objLog.Name)
        
        'Create log object
        Set objLogGenerator = CreateLogGenerator(strLogName)
        
        On Error Resume Next
        If Not objLogGenerator Is Nothing Then
            If objLogGenerator.CanDrawLog(objLog) Then
                'Clear and redraw log
                If Config.NewDocument Then
                    objLogGenerator.ClearLog objLog
                End If
                objLogGenerator.GenerateLog objLog, objConnection, HoleId, DepthType
            End If
            
            'Convert lithology log
            If UCase$(objLog.Name) = LogTitleCuttingsLithology Then ' Litho log
                'objBoreHole.AddLog objBoreHole.ConvertLogTo(objLog.Name, 7)  'Try converting to comment log
                Dim objLogLitho As Object
                Set objLogLitho = objBoreHole.ConvertLogTo(objLog.Name, 7)
                'objBoreHole.AddLog objLog
            End If
        End If
        
        intTotalProgress = intTotalProgress + intIncrement
        RaiseEvent ProgressChanged(Me, intTotalProgress)
        
        On Error GoTo ErrorHandler
    Next i
    
    'Generate log from las file
    If Config.ImportLasFile Then
        Dim objLASImport As LASImporter
        Set objLASImport = New LASImporter
        objLASImport.Init objConnection, HoleId
        
        Dim strLASFile, strAllFiles As String
        Dim strAliasFile As String
        For Each strLASFile In Config.LasFiles
            If strAllFiles <> "" Then
                strAllFiles = strAllFiles + ", "
            End If
            strAllFiles = strAllFiles + CStr(strLASFile)
            strAliasFile = Config.AliasFileUsed
            objLASImport.Import CStr(strLASFile), objBoreHole, CStr(strAliasFile)
        Next
'        objApp.FileImport strAllFiles, True
    End If
    
    If Config.ImportAsciiFile And Config.AsciiFile <> "" Then
        Dim objBoreHoleFromAscii
        Set objBoreHoleFromAscii = objApp.FileImport(Config.AsciiFile, True)
        
        'Now add to existing log
        For i = 0 To objBoreHoleFromAscii.NbOfLogs - 1
            objBoreHole.AddLog objBoreHoleFromAscii.Log(i)
        Next i
        
        'Close Borehole from ascii
        objApp.ShowWindow
        objApp.CloseBorehole False ', objBoreHoleFromAscii  ', "" 'No need to pass document title since this will be the last one added
        
    End If
    
    'add YFC 20120605 Refresh automatic
    If Config.NewDocument Then
        objBoreHole.ApplyTemplate TemplateFilePath
    End If
    
    RaiseEvent ProgressChanged(Me, 100)
    
    objConnection.Close
    Set objConnection = Nothing
    
    'Save the template
    '//objBoreHole.SaveAs OutputFilePath
    
    MsgBox "WellCAD log has been generated.", vbInformation
    
 '   objApp.ShowWindow
'    objApp.SetFocus
    
    
    Set objApp = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Set objApp = Nothing
    
    Err.Raise ErrorNumberOffset + 100, "LogManager.GenerateLog", Err.Description
    
End Sub

'Abstract   : Populate WellCAD's header with information from R-WEB.
Public Sub GenerateHeader(ByVal Header As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String)
    
    Dim strSql As String
    strSql = "Select LU_Well_Classification.Class_Name, LU_Geodetic_Ellipsoid.Ellipsoid, LU_Geodetic_Datum.Geodetic_Datum, LU_Well_Elevations.ElevationType, Well_Table.Permanent_Datum, Well_Table.Water_Depth, Well_Table.Planned_TD, Well_Table.Post_Drill_TD, tblSideTrack.Easting AS BHEasting, tblSideTrack.Northing as BHNorthing, Well_Table.Well, Well_Table.Contract_Operator, LU_Country.Country, Well_Table.Primary_Objective, Well_Table.Secondary_Objective, Well_Table.Licence_Number, " + _
        "Well_Table.Rig_Name, Well_Table.Lat_Deg as [Surface_Lat_Deg], Well_Table.Lat_Min as [Surface_Lat_Min], Well_Table.Lat_Sec as [Surface_Lat_Sec], " + _
        "Well_Table.Long_Deg as [Surface_Long_Deg], Well_Table.Long_Min as [Surface_Long_Min], Well_Table.Long_Sec as [Surface_Long_Sec], " + _
        "Well_Table.Field,  Well_Table.State, Well_Table.Easting, Well_Table.Northing, UTM_Zone, Well_Table.Seismic_Reference, Well_Table.Rig_RT_Above_Datum, " + _
        "Well_Table.Spud_Date, Well_Table.Date_TD_Reached, Well_Table.Date_Finished, Well_Table.DateOnContract, Well_Table.DateOffContract, Well_Table.Date_on_Location, " + _
        "tblSideTrack.Lat_Deg as [Bottom_Lat_Deg], tblSideTrack.Lat_Min as [Bottom_Lat_Min], tblSideTrack.Lat_Sec as [Bottom_Lat_Sec], " + _
        "tblSideTrack.Long_Deg as [Bottom_Long_Deg], tblSideTrack.Long_Min as [Bottom_Long_Min], tblSideTrack.Long_Sec as [Bottom_Long_Sec], " + _
        "LU_Well_Elevations.ElevationType, Well_Table.Geological_Summary, Well_Table.Drilling_Summary, Wireline_Header_Table.Loggers_Depth, Wireline_Header_Table.Max_Deviation " + _
        "From ((((((Well_Table Inner Join tblSideTrack " + _
        "On Well_Table.Seq = tblSideTrack.WellID) Inner Join LU_Well_Elevations On Well_Table.WEAuto = LU_Well_Elevations.WEAuto) " + _
        "Inner Join Wireline_Header_Table ON tblSideTrack.HoleID  = Wireline_Header_Table.HoleID) " + _
        "Inner Join LU_Country On Well_Table.Country_ID = LU_Country.Country_ID) " + _
        "Inner Join LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID) " + _
        "Inner Join LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID) " + _
        "Inner Join LU_Well_Classification ON  Well_Table.StatusID = LU_Well_Classification.WellClassID " + _
        "Where tblSideTrack.HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Exit Sub
    End If
    
    Header.ItemText "NAME", Trim$(adrData("Well") & "")
    Header.ItemText "OPERATOR", Trim$(adrData("Contract_Operator") & "")
    Header.ItemText "COUNTRY", Trim$(adrData("Country") & "")
    Header.ItemText "PRIMARY", Trim$(adrData("Primary_Objective") & "")
    Header.ItemText "SECONDARY", Trim$(adrData("Secondary_Objective") & "")
    Header.ItemText "LICENCE", Trim$(adrData("Licence_Number") & "")
    Header.ItemText "RIG", Trim$(adrData("Rig_Name") & "")
    Header.ItemText "SURFACELOCATIONLAT", GetLatitude(SqlUtil.GetDoubleValue(adrData("Surface_Lat_Deg")), SqlUtil.GetDoubleValue(adrData("Surface_Lat_Min")), SqlUtil.GetDoubleValue(adrData("Surface_Lat_Sec")))
    Header.ItemText "SURFACELOCATIONLONG", GetLongitude(SqlUtil.GetDoubleValue(adrData("Surface_Long_Deg")), SqlUtil.GetDoubleValue(adrData("Surface_Long_Min")), SqlUtil.GetDoubleValue(adrData("Surface_Long_Sec")))
    Header.ItemText "BOTTOMHOLELOCATIONLAT", GetLatitude(SqlUtil.GetDoubleValue(adrData("Bottom_Lat_Deg")), SqlUtil.GetDoubleValue(adrData("Bottom_Lat_Min")), SqlUtil.GetDoubleValue(adrData("Bottom_Lat_Sec")))
    Header.ItemText "BOTTOMHOLELOCATIONLONG", GetLongitude(SqlUtil.GetDoubleValue(adrData("Bottom_Long_Deg")), SqlUtil.GetDoubleValue(adrData("Bottom_Long_Min")), SqlUtil.GetDoubleValue(adrData("Bottom_Long_Sec")))
    Header.ItemText "DATUM", Trim$(adrData("ElevationType") & "")
    Header.ItemText "GEOSUMMARY", Trim$(adrData("Geological_Summary") & "")
    Header.ItemText "DRILLINGSUMMARY", Trim$(adrData("Drilling_Summary") & "")
    
    '// New addition from Brett on June 4, 2010
    Header.ItemText "DATE", Format$(Date, "dd MMM yyyy")
    Header.ItemText "FIELD", Trim$(adrData("Field") & "")
    Header.ItemText "STATE", Trim$(adrData("State") & "")
    Header.ItemText "EASTING", CStr(SqlUtil.GetDoubleValue(adrData("Easting")))
    Header.ItemText "NORTHING", CStr(SqlUtil.GetDoubleValue(adrData("Northing")))
    Header.ItemText "UTM", CStr(SqlUtil.GetIntegerValue(adrData("UTM_Zone")))
    Header.ItemText "SEISMIC", Trim$(adrData("Seismic_Reference") & "")
    Header.ItemText "RTELEVATION", CStr(UnitUtil.ToCurrentUnitSystem("Well_Table", adrData.Fields("Rig_RT_Above_Datum"), "Rig_RT_Above_Datum")) + " " + UnitUtil.GetCurrentUnit("Well_Table", "Rig_RT_Above_Datum")
    Header.ItemText "SPUD", SqlUtil.FormatDate(adrData("Spud_Date"))
    Header.ItemText "TDDATE", SqlUtil.FormatDate(adrData("Date_TD_Reached"))
    Header.ItemText "COMPLETIONDATE", SqlUtil.FormatDate(adrData("Date_Finished"))
    
    '//New addition from Yadi on May 4, 2012
    Header.ItemText "RLOCDATE", SqlUtil.FormatDate(adrData("Date_on_Location"))
    Header.ItemText "RCONTRACTDATE", SqlUtil.FormatDate(adrData("DateOnContract"))
    Header.ItemText "ROFFCONTRACTDATE", SqlUtil.FormatDate(adrData("DateOffContract"))
    Header.ItemText "PERMANENTDATUM", Trim$(adrData("ElevationType") & "")
    Header.ItemText "WATERDEPTH", CStr(SqlUtil.GetDoubleValue(adrData("Water_Depth")))
    Header.ItemText "PLANNEDTD", CStr(SqlUtil.GetDoubleValue(adrData("Planned_TD")))
    Header.ItemText "DRILLERSTD", CStr(SqlUtil.GetDoubleValue(adrData("Post_Drill_TD")))
    Header.ItemText "LOGGERSDEPTH", CStr(SqlUtil.GetDoubleValue(adrData("Loggers_Depth")))
    Header.ItemText "MAXDEVIATION", CStr(SqlUtil.GetDoubleValue(adrData("Max_Deviation")))
    Header.ItemText "BOTTOMHOLENORTHING", CStr(SqlUtil.GetDoubleValue(adrData("BHNorthing")))
    Header.ItemText "BOTTOMHOLEEASTING", CStr(SqlUtil.GetDoubleValue(adrData("BHEasting")))
    Header.ItemText "GEODETICDATUM", Trim$(adrData("Geodetic_Datum") & "")
    Header.ItemText "GEODETICELLIPSOID", Trim$(adrData("Ellipsoid") & "")
    Header.ItemText "STATUS", Trim$(adrData("Class_Name") & "")
    
    
    SqlUtil.DestroyRecordset adrData
        
    'Get partner and interests
    strSql = "Select Partner, Block_Interest From Well_Partner_Table Where HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Exit Sub
    End If
    
    Dim strInterest As String
    Do While Not adrData.EOF
        strInterest = strInterest + Trim$(adrData("Partner") & "") + " (" + Trim$(adrData("Block_Interest") & "") + "%) "
        adrData.MoveNext
    Loop
    
    SqlUtil.DestroyRecordset adrData
    
    Header.ItemText "INTEREST", strInterest
    
    'Generate people
    GenerateHeaderPeopleData Header, Connection, HoleId
    
    'Generate data from well casing table
    GenerateHeaderCasingData Header, Connection, HoleId
        
End Sub

'Abstract   : Populate WellCAD header with information from People table
Private Sub GenerateHeaderPeopleData(ByVal Header As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String)

    'New addition from Brett on June 4, 2010: Get people
    Dim strSql As String
    strSql = "Select (IsNull([FName], '') + ' ' + IsNull([SName], '')) As [Full_Name] " + _
        "From [People] Inner Join Well_Table On People.WellID = Well_Table.Seq " + _
        "Inner Join tblSideTrack On Well_Table.Seq = tblSideTrack.WellID " + _
        "Where People.PositionID = '{eb7773c3-b17d-11d5-a285-000039dc3080}' AND tblSideTrack.HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Header.ItemText "WELLSITEGEO", ""
        SqlUtil.DestroyRecordset adrData
    End If
    
    Header.ItemText "WELLSITEGEO", GetList(adrData, "Full_Name")
    SqlUtil.DestroyRecordset adrData
    
End Sub

'Abstract   : Populate WellCAD header with information from well casing table
Private Sub GenerateHeaderCasingData(ByVal Header As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String)

    '// New addition from Brett on June 4, 2010 get casing data
    Dim strSql As String
    strSql = "Select [String], [Shoe], [Hole_Size] From Well_Casing_Table " + _
        "Where [HoleID] = '" + SqlUtil.SqlSafe(HoleId) + "' Order By Seq"
    
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    Header.ItemText "CASINGSTRING", GetList(adrData, "String")
    Header.ItemText "CASINGSHOE", GetList(adrData, "Shoe", True, "Well_Casing_Table")
    Header.ItemText "CASINGSIZE", GetList(adrData, "Hole_Size", True, "Well_Casing_Table")
    
    SqlUtil.DestroyRecordset adrData
    
End Sub

'Abstract   : Convert a recordset to comma separated values.
Private Function GetList(ByVal Data As ADODB.Recordset, _
    ByVal FieldName As String, _
    Optional ByVal UseUnit As Boolean = False, _
    Optional ByVal TableName As String = "" _
    ) As String
    
    'Pass 1
    If Data Is Nothing Then
        GetList = ""
        Exit Function
    End If
    
    'Pass 2
    If Data.RecordCount = 0 Then
        GetList = ""
        Exit Function
    End If
    
    'Convert recordset
    Dim strVal As String, strAllVal As String
    strAllVal = ""
    Data.MoveFirst
    Do While Not Data.EOF
        If UseUnit Then
            strVal = CStr(UnitUtil.ToCurrentUnitSystem(TableName, Data(FieldName), FieldName)) & " " & UnitUtil.GetCurrentUnit(TableName, FieldName)
        Else
            strVal = Trim$(Data(FieldName) & "")
        End If
        If strVal <> "" Then
            If strAllVal <> "" Then
                strAllVal = strAllVal & ", "
            End If
            strAllVal = strAllVal & strVal
        End If
        
        Data.MoveNext
    Loop
    
    'Return
    GetList = strAllVal
    
End Function

Private Function GetLatitude(ByVal Degree As Double, ByVal Minute As Double, ByVal Second As Double) As String
    
    Dim strNorthOrEast As String
    strNorthOrEast = IIf(Degree >= 0, "North", "South")
    GetLatitude = CStr(Degree) & "° " & CStr(Minute) & "' " & CStr(Second) & """ " & strNorthOrEast
    
End Function

Private Function GetLongitude(ByVal Degree As Double, ByVal Minute As Double, ByVal Second As Double) As String
    
    Dim strEastWest As String
    strEastWest = IIf(Degree >= 0, "East", "West")
    GetLongitude = CStr(Degree) & "° " & CStr(Minute) & "' " & CStr(Second) & """ " & strEastWest
    
End Function

'Abstract   : Return all available log titles
Public Function GetLogTitles() As String()
     GetLogTitles = strLogTitles
End Function

'Abstract   : Get all available templates
Public Function GetTemplates() As Collection
    
    Dim objFSO As FileSystemObject
    Set objFSO = New FileSystemObject
    
    Dim objFiles As Files, objFile As File
    Set objFiles = objFSO.GetFolder(Config.TemplateDirectory).Files
    
    Dim objTemplates As Collection
    Set objTemplates = New Collection
    
    For Each objFile In objFiles
        If UCase$(Right$(objFile.Name, 4)) = WellCadLogFileExtension Then
            objTemplates.Add Left$(objFile.Name, Len(objFile.Name) - 4)
        End If
    Next
    
    Set GetTemplates = objTemplates
    
    Set objFSO = Nothing
    
End Function

'Abstract   : ILogGenerator factory
Private Function CreateLogGenerator(ByVal Title As String) As ILogGenerator

    Dim objLogGenerator As ILogGenerator
    Select Case UCase$(Title)
        Case LogTitleTotalGas:
            Set objLogGenerator = New TotalGasLog
        Case LogTitleLessonsLearnt:
            Set objLogGenerator = New LessonsLearntLog
        Case LogTitleCalcimetry:
            Set objLogGenerator = New CalcimetryLog
        Case LogTitleAlkanes:
            Set objLogGenerator = New AlkanesLog
        Case LogTitleIntervals:
            Set objLogGenerator = New SixAMIntervalsLog
        Case LogTitleShows:
            Set objLogGenerator = New SixAMShowsLog
        Case LogTitleAzimuth:
            Set objLogGenerator = New AzimuthLog
        Case LogTitleInclination:
            Set objLogGenerator = New InclinationLog
        Case LogTitleEasting:
            Set objLogGenerator = New EastingLog
        Case LogTitleNorthing:
            Set objLogGenerator = New NorthingLog
        Case LogTitleEngineeringLog:
            Set objLogGenerator = New EngineeringLog
        Case LogTitleChlorides:
            Set objLogGenerator = New ChloridesLog
        Case LogTitleKCl:
            Set objLogGenerator = New KClLog
        Case LogTitleViscosity:
            Set objLogGenerator = New ViscosityLog
        Case LogTitleSolids:
            Set objLogGenerator = New SolidsLog
        Case LogTitleFluidLoss:
            Set objLogGenerator = New FluidLossLog
        Case LogTitleMudWeight:
            Set objLogGenerator = New MudWeightLog
        Case LogTitlePH:
            Set objLogGenerator = New PHLog
        Case LogTitlePVYPRatio:
            Set objLogGenerator = New PVAndYPRatioLog
        Case LogTitleElectricalStability:
            Set objLogGenerator = New ElectricalStabilityLog
        Case LogTitleWaterPhaseSal:
            Set objLogGenerator = New WaterPhaseSalLog
        Case LogTitleWPCaCl2:
            Set objLogGenerator = New WPCaCl2Log
        Case LogTitleFormationTops:
            Dim objFormationTopsLog As FormationTopsLog
            Set objFormationTopsLog = New FormationTopsLog
            objFormationTopsLog.UserSetId = intUserSetId
            Set objLogGenerator = objFormationTopsLog
        Case LogTitleCuttingsLithology:
            Set objLogGenerator = New CuttingsLithologyLog
        
        'Add Oleh Yadi
        '20110319
        '-------------------------------------------
        Case LogTitleROP:
            Set objLogGenerator = New ROPLog
        Case LogTitleWOB:
            Set objLogGenerator = New WOBLog
        Case LogTitleC1:
            Set objLogGenerator = New C1Log
        Case LogTitleC2:
            Set objLogGenerator = New C2Log
        Case LogTitleC3:
            Set objLogGenerator = New C3Log
        Case LogTitleiC4:
            Set objLogGenerator = New iC4Log
        Case LogTitlenC4:
            Set objLogGenerator = New nC4Log
        Case LogTitleiC5:
            Set objLogGenerator = New iC5Log
        Case LogTitlenC5:
            Set objLogGenerator = New nC5Log
        '-------------------------------------------
        
        'Add Oleh Yadi
        '20120504
        '-------------------------------------------
        Case LogTitleTorque:
            Set objLogGenerator = New TorqueLog
            
        Case LogTitleOilShows:
            Set objLogGenerator = New OilShowsLog
            
        Case LogTitleCores:
            Set objLogGenerator = New CoresLog
            
        Case LogTitleTotalGas2:
            Set objLogGenerator = New TotalGas2Log
        '-------------------------------------------
        
        'Add Oleh Yadi
        '20120613
        '-------------------------------------------
        Case LogTitleModifier:
            Set objLogGenerator = New Modifier
            
        '-------------------------------------------
            
    End Select
    
    'Return val
    Set CreateLogGenerator = objLogGenerator
    
End Function

Public Sub ShowDialog(Optional ByVal HoleId As String = "")
    
    'Dim frm As Dialog
    Set frm = New Dialog
    frm.LogManager = Me
    
    If HoleId <> "" Then
        frm.HoleId = HoleId
    End If
    
    frm.Show 'vbModal
    
'    Do While Not blnAppClosed
'        DoEvents
'    Loop
    
End Sub
 
'Abstract   : Destructor of this class
Private Sub Class_Terminate()

    Set objBoreHole = Nothing
    Set objApp = Nothing
    
End Sub


