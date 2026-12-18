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

Public Enum LinkModuleConstants
   None = 0
   MainWell = 1   'WellEdit
   Logging = 2
   LWD = 3
   Cuttings = 4
   Pretest = 5
   SidewallCore = 6
   RotarySidwallCore = 7
   Coring = 8
   BitRunData = 9
   DGR = 10
   Survey = 11
   FormationTops = 12
   Targets = 13
   Casing = 14
   Plugs = 15
   Personnel = 16
   Contractors = 17
End Enum


Private m_Discuss As frmDiscussion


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

Public Sub SetHelp(szHelpPath As String)
   App.HelpFile = szHelpPath
End Sub

Public Sub ShowDiscussion(Optional ByVal LinkItem As LinkModuleConstants = None, Optional ByVal hOwner)

   Screen.MousePointer = vbHourglass
   
   RWEB_Open
   RWEB_Close

'   ShowStatus ("Loading Wireline Logging run data for " & Trim(sWellName) & "...")
   Set m_Discuss = New frmDiscussion
   m_Discuss.LinkModule = LinkItem
'   ShowStatus ("")
   Screen.MousePointer = vbDefault
   'frmWLPressureHeader.Show vbModal, Me
'   Me.Enabled = False
   If Not IsMissing(hOwner) Then
      m_Discuss.Show vbModal, hOwner
   Else
      m_Discuss.Show vbModal
   End If
End Sub

Private Sub Class_Initialize()
   Set m_Discuss = Nothing
End Sub

Private Sub Class_Terminate()
   Set m_Discuss = Nothing
End Sub
