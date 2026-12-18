VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsWellSecurity"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

Option Explicit



' ## Private declarations
Private mUserLevel As Integer
Private mConnectionString As String
Private mErrorNumber As Long
Private mErrorMsg As String
Private mblnRefreshWellSecurity As Boolean
Private mstrCurrentWell As String               ' ## The currently selected well (in R-WEB)
Private mstrCurrentWellID As String             ' ## The currently selected well ID (in R-WEB)

Private adcMain As ADODB.Connection

Public Sub WellSecurity()

    'This should be: If Not (mUserLevel = 1) then ...
    'Note: Nobody is getting to this section except admin
    'because the menu option is greyed out for others. (Rob Francis)
    If Not (mUserLevel = 1) Then
        mErrorNumber = 1
        mErrorMsg = "Invalid UserLevel"
        Exit Sub
    Else
        Load frmWellSecurity
        frmWellSecurity.ConnectionString = mConnectionString
        frmWellSecurity.mstrCurrentWell = mstrCurrentWell
        frmWellSecurity.mstrCurrentWellID = mstrCurrentWellID
        frmWellSecurity.Initialise
        If frmWellSecurity.ErrorNumber <> 0 Then
            mErrorNumber = frmAddUser.ErrorNumber
            mErrorMsg = frmWellSecurity.ErrorMsg
            mblnRefreshWellSecurity = False
        Else
            frmWellSecurity.Show vbModal
            mblnRefreshWellSecurity = frmWellSecurity.gblnRefreshWellSecurity
        End If
    End If
 
    Unload frmWellSecurity
  
End Sub


Public Property Let ConnectionString(ByVal vNewValue As String)
    mConnectionString = vNewValue
End Property


Public Property Let UserLevel(ByVal vNewValue As Integer)
    mUserLevel = vNewValue
End Property

Public Property Let CurrentWell(ByVal vNewValue As String)
    mstrCurrentWell = vNewValue
End Property

Public Property Let CurrentWellID(ByVal vNewValue As String)
    mstrCurrentWellID = vNewValue
End Property


Public Property Get ErrorMsg() As String
    ErrorMsg = mErrorMsg
End Property


Public Property Get ErrorNumber() As Integer
    ErrorNumber = mErrorNumber
End Property


Private Sub Class_Initialize()
    mUserLevel = 0
    mConnectionString = ""
    mErrorNumber = 0
    mErrorMsg = ""
    mblnRefreshWellSecurity = False
    mstrCurrentWell = ""
    mstrCurrentWellID = ""
End Sub

Public Property Get RefreshWellSecurity() As Boolean
   RefreshWellSecurity = mblnRefreshWellSecurity
End Property

Public Property Let RefreshWellSecurity(ByVal vNewValue As Boolean)
   mblnRefreshWellSecurity = vNewValue
End Property

Private Sub OpenConnection()
    
    If adcMain Is Nothing Then
        Set adcMain = New ADODB.Connection
    End If
    adcMain.Open mConnectionString
    
End Sub

Private Sub CloseConnection()
    
    If Not adcMain Is Nothing Then
        If adcMain.State <> adStateClosed Then
            adcMain.Close
        End If
    End If
    
End Sub

