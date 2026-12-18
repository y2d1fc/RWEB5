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
Option Explicit

'AS-20140430   survey import flag
Const bImportGeoPosition_Default As Boolean = True
Private bImportGeoPosition As Variant

Private cn As ADODB.Connection

Private mPasteCaption As String
Private mDataTable As String
Private mPKeyName As String
Private mFKeyID As String
Private mFKeyName As String

Private mvarFieldDefs As CFieldDefs

Private lvarElevationCode As String
Private mStartWidth As Single
Private mStartHeight As Single

Public Sub InitFormSize(initWidth As Single, initHeight As Single)
   mStartWidth = initWidth
   mStartHeight = initHeight
End Sub

Public Property Let PasteCaption(ByVal vData As String)
    mPasteCaption = vData
End Property
Public Property Get PasteCaption() As String
    PasteCaption = mPasteCaption
End Property

'Private mvarAvailFields As CFields
'Private mvarExportFields As Collection
'
'
Public Property Get FieldDefs() As CFieldDefs
   If mvarFieldDefs Is Nothing Then
      Set mvarFieldDefs = New CFieldDefs
   End If

   Set FieldDefs = mvarFieldDefs
End Property
Public Property Set FieldDefs(vData As CFieldDefs)
    Set mvarFieldDefs = vData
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



'Public Property Get ExportFields() As Collection
'    If mvarExportFields Is Nothing Then
'        Set mvarExportFields = New Collection
'    End If
'
'    Set ExportFields = mvarExportFields
'End Property
'Public Property Set ExportFields(vData As Collection)
'    Set mvarExportFields = vData
'End Property

Public Property Let DataTable(ByVal vData As String)
    mDataTable = vData
End Property
Public Property Get DataTable() As String
    DataTable = mDataTable
End Property

Public Property Let PKeyName(ByVal vData As String)
    mPKeyName = vData
End Property
Public Property Get PKeyName() As String
    PKeyName = mPKeyName
End Property

Public Property Let FKeyID(ByVal vData As String)
    mFKeyID = vData
End Property
Public Property Get FKeyID() As String
    FKeyID = mFKeyID
End Property

Public Property Let FKeyName(ByVal vData As String)
    mFKeyName = vData
End Property
Public Property Get FKeyName() As String
    FKeyName = mFKeyName
End Property

Public Property Let RWEB_Path(ByVal vData As String)
    g_RWEB_Path = vData
End Property
Public Property Get RWEB_Path() As String
    RWEB_Path = g_RWEB_Path
End Property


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

Public Sub InitGlobals()
   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_ConnectionString
   g_CU.Load g_ConnectionString, g_UnitStr
      
   Set g_CUsi = New PDSIUOM.uomsi
   g_CUsi.ConnectionString = g_ConnectionString
   g_CUsi.Load g_ConnectionString ', g_UnitStr

   GetWellElevationCode g_WellID
End Sub

Public Sub Paste()
Dim oForm As frmPasteData
Dim oField As CFieldDef

   Screen.MousePointer = vbHourglass
   
   Set oForm = New frmPasteData
   Set oForm.StdFuncs = Me
   
   oForm.InitFormSize mStartWidth, mStartHeight
   oForm.Init
   oForm.Show vbModal ', Me
   
   'Grab
   
   Set oForm = Nothing
   Screen.MousePointer = vbDefault
  
End Sub


Private Sub Class_Initialize()
   Set cn = New ADODB.Connection
   Set mvarFieldDefs = New CFieldDefs
End Sub


Private Sub Class_Terminate()
   Set mvarFieldDefs = Nothing
'   Set mvarExportFields = Nothing
   
   If Not (cn Is Nothing) Then
      If cn.State <> adStateClosed Then
         cn.Close
      End If
      Set cn = Nothing
   End If
End Sub


Private Function GetElevationCode() As String

End Function


Public Sub AddColumnDef(ByVal szDataName As String, ByVal szFriendlyName As String, ByVal bHasUOM As Boolean, ByVal bIsDate As Boolean, ByVal bIsText As Boolean, Optional ByVal nMaxLen As Long = 0, Optional ByVal bIsBool As Boolean = False, Optional ByVal bIsMandatory As Boolean = False)
Dim colDef As CFieldDef
Dim sCap As String
Dim sUOMLabel As String
Dim sCap2 As String
Dim iSubCap As Long

   Set colDef = New CFieldDef
   colDef.DataName = szDataName
   colDef.FriendlyName = szFriendlyName
   colDef.MapColumnNo = -1
   
   colDef.HasUOM = bHasUOM
   If bHasUOM Then
      sCap = szFriendlyName
      sUOMLabel = g_CU.Label(mDataTable, szDataName)  'Wireline_Pressure_Data_Table
      colDef.UnitName = sUOMLabel
      colDef.AltUnitName = sUOMLabel
      sCap = Replace(sCap, "(x", "(" & sUOMLabel)
      colDef.FriendlyName = sCap
   End If
   
   sCap = colDef.FriendlyName
   sCap = Replace(sCap, "TVDxx", "TVD" & g_ElevationCode)
   colDef.FriendlyName = sCap
   

   sCap2 = ""
   iSubCap = InStr(1, sCap, "{")
   If iSubCap > 0 Then
      sCap2 = Mid$(sCap, iSubCap)
      
      If InStr(1, sCap2, "}") Then
         sCap2 = Mid$(sCap2, 1, InStr(1, sCap2, "}"))
      End If
      
      sCap = Mid$(sCap, 1, iSubCap - 1) + Mid$(sCap, iSubCap + Len(sCap2))
   End If
      
   'Take out UOM
   If InStr(1, sCap, "(") Then
      sCap = Mid$(sCap, 1, InStr(1, sCap, "(") - 1)
   End If
   
   sCap2 = Replace(sCap2, "{", "")
   sCap2 = Replace(sCap2, "}", "")
      
   
   colDef.Heading = sCap & sCap2
   
   colDef.FriendlyName = Replace(colDef.FriendlyName, "{", "")
   colDef.FriendlyName = Replace(colDef.FriendlyName, "}", "")
   
   colDef.IsDate = bIsDate
   colDef.IsText = bIsText
   colDef.MaxTextLen = nMaxLen
   colDef.IsBoolean = bIsBool
   colDef.IsMandatory = bIsMandatory
   
   'colColumnDefs.Add colDef
   mvarFieldDefs.AddItem colDef
   ReleaseObject colDef
End Sub

