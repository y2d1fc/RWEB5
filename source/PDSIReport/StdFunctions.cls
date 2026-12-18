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
Attribute VB_Ext_KEY = "Member0" ,"CFigures"
Attribute VB_Ext_KEY = "Member1" ,"CReportObjects"
Attribute VB_Ext_KEY = "Member2" ,"CSections"
Attribute VB_Ext_KEY = "Member3" ,"CTexts"
Option Explicit

Private cn As ADODB.Connection
Public mcolFigures As CFigures
Private mvarCFigures As CFigures
Private mvarCFiles As CFigures
Private mvarCSections As CSections
Private mvarCReportObjects As CReportObjects
Private mvarCTexts As CTexts
Private mvarCREX As Collection
Private mvarImages As Variant

'To fire this event, use RaiseEvent with the following syntax:
'RaiseEvent PassError[(arg1, arg2, ... , argn)]
Public Event PassError(ByVal ErrNo As Long, ByVal ErrMsg As String)

Public Property Get CTexts() As CTexts
    If mvarCTexts Is Nothing Then
        Set mvarCTexts = New CTexts
    End If

    Set CTexts = mvarCTexts
End Property
Public Property Set CTexts(vData As CTexts)
    Set mvarCTexts = vData
End Property

Public Property Get CREX() As Collection
    If mvarCREX Is Nothing Then
        Set mvarCREX = New Collection
    End If

    Set CREX = mvarCREX
End Property
Public Property Set CREX(vData As Collection)
    Set mvarCREX = vData
End Property


Public Property Get CSections() As CSections
    If mvarCSections Is Nothing Then
        Set mvarCSections = New CSections
    End If

    Set CSections = mvarCSections
End Property
Public Property Set CSections(vData As CSections)
    Set mvarCSections = vData
End Property

Public Property Get CReportObjects() As CReportObjects
    If mvarCReportObjects Is Nothing Then
        Set mvarCReportObjects = New CReportObjects
    End If

    Set CReportObjects = mvarCReportObjects
End Property
Public Property Set CReportObjects(vData As CReportObjects)
    Set mvarCReportObjects = vData
End Property


Public Property Get CFigures() As CFigures
   If mvarCFigures Is Nothing Then
      Set mvarCFigures = New CFigures
   End If

   Set CFigures = mvarCFigures
End Property
Public Property Set CFigures(vData As CFigures)
   Set mvarCFigures = vData
End Property


Public Property Get CFiles() As CFigures
   If mvarCFiles Is Nothing Then
      Set mvarCFiles = New CFigures
   End If

   Set CFiles = mvarCFiles
End Property
Public Property Set CFiles(vData As CFigures)
   Set mvarCFiles = vData
End Property

Private Sub Class_Terminate()
   If Not (mvarCReportObjects Is Nothing) Then
      Set mvarCReportObjects = Nothing
   End If
   If Not (mvarCSections Is Nothing) Then
      Set mvarCSections = Nothing
   End If
   If Not (mvarCFigures Is Nothing) Then
      Set mvarCFigures = Nothing
   End If
   If Not (mvarCTexts Is Nothing) Then
      Set mvarCTexts = Nothing
   End If
   If Not (mvarCFiles Is Nothing) Then
      Set mvarCFiles = Nothing
   End If

End Sub
Public Property Let TheImages(vData As Variant)
    'Receive images package
    mvarImages = vData
    
    'set public images bag
    Set oImagesBag = New PropertyBag
    oImagesBag.Contents = mvarImages
End Property

Public Property Get TheImages() As Variant
    TheImages = mvarImages
End Property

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

Public Property Let HoleID(ByVal vData As String)
    g_HoleID = vData
End Property
Public Property Get HoleID() As String
    HoleID = g_HoleID
End Property

Public Property Let UserID(ByVal vData As String)
    g_UserID = vData
End Property
Public Property Get UserID() As String
    UserID = g_UserID
End Property

Public Property Let AllowREXAccess(ByVal vData As Boolean)
    g_AllowREXAccess = vData
End Property
Public Property Get AllowREXAccess() As Boolean
    AllowREXAccess = g_AllowREXAccess
End Property

Public Property Let UnitStr(ByVal vData As String)
    g_UnitStr = vData
End Property
Public Property Get UnitStr() As String
    UnitStr = g_UnitStr
End Property


Public Property Let UserSet(ByVal vData As String)
    g_UserSet = vData
End Property
Public Property Get UserSet() As String
    UserSet = g_UserSet
End Property


Public Property Let RWEB_Path(ByVal vData As String)
    g_RWEB_Path = vData
End Property
Public Property Get RWEB_Path() As String
    RWEB_Path = g_RWEB_Path
End Property

Public Property Let IsReadOnly(ByVal Value As Boolean)
    modMain.g_blnIsReadOnly = Value
End Property

Public Property Get IsReadOnly() As Boolean
    IsReadOnly = modMain.g_blnIsReadOnly
End Property

Public Property Get sDBPath() As String
    sDBPath = modMain.sDBPath
End Property

Public Property Let sDBPath(ByVal Value As String)
    modMain.sDBPath = Value
End Property

'Methods
'========

Public Sub Report(Optional ByVal hOwner)  'Optional ByVal WizModule As WizModuleConstants = wzNoModule)
Dim ofrmReport As frmReport

   RWEB_Open
   RWEB_Close
   
   g_ElevationCode = "xx"
   
   If FileExist(App.Path & "\RWEB-5.chm") Then
      App.HelpFile = App.Path & "\RWEB-5.chm"
   Else
      App.HelpFile = ""
   End If
   
   'Load frmReport
   Set ofrmReport = New frmReport
   Set ofrmReport.stdFuncs = Me
   'frmReport.LoadTemplate
   
   If Not IsMissing(hOwner) Then
      ofrmReport.Show vbModal, hOwner
   Else
      ofrmReport.Show vbModal
   End If
   
   ReleaseObject ofrmReport
End Sub


Private Function FileExist(pathName As String) As Boolean
Dim fn As Integer
    
    On Error Resume Next
    fn = FreeFile
    Err.number = 0
    Open pathName For Input As fn
    If Err.number = 53 Then
        FileExist = False
        Err.number = 0
    Else
        FileExist = True
        Err.number = 0
    End If
    Close fn
    On Error GoTo 0
    
End Function

