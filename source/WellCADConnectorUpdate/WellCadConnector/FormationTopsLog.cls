VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormationTopsLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private intUserSetId As Integer

Private Sub Class_Initialize()
    intUserSetId = 1 'Default is Wellsite Geologist
End Sub

Public Property Get UserSetId() As Integer
    UserSetId = intUserSetId
End Property

Public Property Let UserSetId(ByVal Value As Integer)
    intUserSetId = Value
End Property

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 18)  'Strata log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    
    Dim objArray()
    objArray = MakeNewArray(0)
    Log.DataTable = objArray
    
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Get data
    Dim strSql As String
    strSql = MakeSql(HoleId)
    
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Exit Sub
    End If
    
    Dim objArray()
    Dim intRow As Integer
    objArray = MakeArray(Log, adrData.RecordCount, intRow)
    
    Dim i As Integer, dblTopDepth As Double, dblBottomDepth As Double
    Dim dblLastTopDepth As Double, dblLastThickness As Double, strLastAgeMin As String, strLastFormationName As String
    i = intRow
    Do While Not adrData.EOF
        If i > intRow Then 'Populate data for previous record since we need current's top depth
            dblTopDepth = UnitUtil.ToCurrentUnitSystem("Well_Formation_Tops_Table", adrData.Fields("Actual_Prognosis_MD"))
            If dblLastThickness = 0 Then
                dblBottomDepth = dblTopDepth - 0.01
            Else
                dblBottomDepth = dblLastTopDepth + dblLastThickness
                If dblBottomDepth > dblTopDepth Then
                    dblBottomDepth = dblTopDepth
                End If
            End If
            
            
            objArray(i - 1, 0) = dblLastTopDepth
            objArray(i - 1, 1) = dblBottomDepth
            objArray(i - 1, 2) = strLastAgeMin
            objArray(i - 1, 3) = strLastFormationName
        End If
        
'        dblTopDepth = UnitUtil.ToCurrentUnitSystem("Well_Formation_Tops_Table", adrData.Fields("Actual_Prognosis_TVD"))
'        dblBottomDepth = dblTopDepth + UnitUtil.ToCurrentUnitSystem("Well_Formation_Tops_Table", adrData.Fields("ThicknessTVT"))
'
'        objArray(i, 0) = dblTopDepth
'        objArray(i, 1) = dblBottomDepth
'        objArray(i, 2) = Trim$(adrData("Age_min") & "")
'        objArray(i, 3) = Trim$(adrData("Formation_Name") & "")

        dblLastTopDepth = UnitUtil.ToCurrentUnitSystem("Well_Formation_Tops_Table", adrData.Fields("Actual_Prognosis_MD"))
        dblLastThickness = UnitUtil.ToCurrentUnitSystem("Well_Formation_Tops_Table", adrData.Fields("ThicknessMD"))
        strLastAgeMin = Trim$(adrData("Age_min") & "")
        strLastFormationName = Trim$(adrData("Formation_Name") & "")
        
        i = i + 1
        adrData.MoveNext
    Loop
    
    'Don't forget to create data for last record
    dblBottomDepth = dblLastTopDepth + dblLastThickness
    objArray(i - 1, 0) = dblLastTopDepth
    objArray(i - 1, 1) = dblBottomDepth
    objArray(i - 1, 2) = strLastAgeMin
    objArray(i - 1, 3) = strLastFormationName
    
'    For i = 0 To UBound(objArray, 1)
'        Debug.Print objArray(i, 0), objArray(i, 1), objArray(i, 2), objArray(i, 3)
'    Next i
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    Log.DataTable = objArray
    
    SqlUtil.DestroyRecordset adrData
    
End Sub

Private Function MakeSql(ByVal HoleId As String)
    
'    MakeSql = "Select isnull(Well_Formation_Tops_Table.Actual_Prognosis_TVD, 0) as Actual_Prognosis_TVD,  isnull(Well_Formation_Tops_Table.ThicknessTVT, 0) as ThicknessTVT, " + _
'        "LU_Formations.Formation_Name, LU_Formations.Age_min " + _
'        "From Well_Formation_Tops_Table Inner Join LU_Formations " + _
'        "On Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID And Well_Formation_Tops_Table.BasinID = LU_Formations.BasinId " + _
'        "Where Well_Formation_Tops_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "' And Well_Formation_Tops_Table.UserSetID = " + CStr(intUserSetId)

    MakeSql = "Select isnull(Well_Formation_Tops_Table.Actual_Prognosis_MD, 0) as Actual_Prognosis_MD,  isnull(Well_Formation_Tops_Table.ThicknessMD, 0) as ThicknessMD, " + _
        "LU_Formations.Formation_Name, LU_Formations.Age_min " + _
        "From Well_Formation_Tops_Table Inner Join LU_Formations " + _
        "On Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID And Well_Formation_Tops_Table.BasinID = LU_Formations.BasinId " + _
        "Where Well_Formation_Tops_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "' And Well_Formation_Tops_Table.UserSetID = " + CStr(intUserSetId)
        
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Well_Formation_Tops_Table.Actual_Prognosis_MD")
    End If
    
    MakeSql = MakeSql + " Order By Well_Formation_Tops_Table.Actual_Prognosis_MD"
    
End Function

Private Function MakeArray(ByVal Log As Object, ByVal RecordCount As Long, ByRef StartRow As Integer) As Variant()
    
    On Error GoTo ErrorHandler
    
    If Config.NewDocument Then
        MakeArray = MakeNewArray(RecordCount)
        StartRow = 1
        Exit Function
    End If
    
    Dim objExistingData()
    objExistingData = Log.DataTable
    
    If Not IsArray(objExistingData) Then
        MakeArray = MakeNewArray(RecordCount)
        StartRow = 1
        Exit Function
    End If
    
    Dim objArr()
    ReDim objArr(0 To (UBound(objExistingData, 1) + RecordCount), 0 To 5)
    CopyArray objExistingData, objArr
    StartRow = UBound(objExistingData, 1) + 1
    MakeArray = objArr
    
    Exit Function
    
ErrorHandler:
    
    MakeArray = MakeNewArray(RecordCount)
    StartRow = 1
    
End Function

Private Function MakeNewArray(ByVal RecordCount As Long) As Variant()
    
    Dim objArray()
    ReDim objArray(0 To RecordCount, 0 To 5)
    objArray(0, 0) = "Top Depth"
    objArray(0, 1) = "Bot Depth"
    objArray(0, 2) = "Series"
    objArray(0, 3) = "Formation"
    objArray(0, 4) = "Top Contact"
    objArray(0, 5) = "Bot Contact"
    
    MakeNewArray = objArray
    
End Function
