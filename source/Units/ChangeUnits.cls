VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ChangeUnits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mDisplayUnit As String
Private mConnectionString As String
Private mUserLevel As Integer
Private mErrorNumber As Long
Private mErrorMsg As String
Public Property Get UserLevel() As Integer
  UserLevel = mUserLevel
End Property
Public Property Let UserLevel(ByVal vNewValue As Integer)
   mUserLevel = vNewValue
End Property
Public Property Get ConnectionString() As String
  ConnectionString = mConnectionString
End Property
Public Property Let ConnectionString(ByVal vNewValue As String)
  mConnectionString = vNewValue
End Property
Public Property Get ErrorMsg() As String
  ErrorMsg = mErrorMsg
End Property
Public Property Get ErrorNumber() As Long
  ErrorNumber = mErrorNumber
End Property
Public Property Get DisplayUnit() As String
  DisplayUnit = mDisplayUnit
End Property
Public Property Let DisplayUnit(ByVal vNewValue As String)
   mUserLevel = vNewValue
End Property
Public Sub ChangeUnits()
  
  Const General_User = 4              ' read-only access
  Const Admin_User = 1                ' can set passwords but no other access
  Const WellSite_User = 3             ' read and write, except reference and passwords
  Const Ops_User = 2                  ' read and write, except passwords
  Const Programmer = 99               ' programmer access
  
  Dim sMsg As String
  Dim strConn As String
  Dim dField As String
  
' check user level
  If mUserLevel <> Ops_User And mUserLevel <> Programmer Then
    mErrorNumber = 100
    mErrorMsg = "User security level is not valid."
    Exit Sub
  End If
  
' check something is in connection string
  If Len(mConnectionString) = 0 Then
    mErrorNumber = 110
    mErrorMsg = "Empty connection string."
    Exit Sub
  End If
    
' Get current output units display setting
  App.Title = "R-Web SQL"
  OpenSettingsRS
  dField = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
  If dField = "" Then
    dField = "MetricUnits_Id"
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", dField
    SaveSettingsRS
  End If
  
  CloseSettingsRS
  mDisplayUnit = dField

  Load frmSetCategoryUnits
  
  With frmSetCategoryUnits
    .dField = dField
    .strConn = mConnectionString
    .bProgrammer = (mUserLevel = Programmer)
    .Initialise
    .RefetchData
    If .lErrorNumber <> 0 Then
      mErrorNumber = .lErrorNumber
      mErrorMsg = .sErrorMsg
      Unload frmSetCategoryUnits
      Exit Sub
    Else
      .Show vbModal
      mDisplayUnit = .dField
      Unload frmSetCategoryUnits
    End If
  End With
End Sub

Private Sub Class_Initialize()
  mConnectionString = ""
  mUserLevel = 0
  mErrorMsg = ""
  mErrorNumber = 0
End Sub
