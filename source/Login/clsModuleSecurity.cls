VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModuleSecurity"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' ##MODULE_SUMMARY This class is primarily for checking a user's module security permissions.
' ##MODULE_EXAMPLEINTRO Dim objModUser as New clsModuleUser
' ##MODULE_EXAMPLEINTRO OpenModuleSecuritySettings(strUserID, strWellID, strDBConnection)
' ##MODULE_EXAMPLEINTRO If GetReadStatusByName("PRESSURE") Then ...
' ##MODULE_EXAMPLEINTRO CloseModuleSecuritySettings
' ##MODULE_REMARKS None

Option Explicit

Private Const ERROR_BASE As Long = 10000
Private Const ERROR_SOURCE As String = "ModuleSecurity"

Public Enum AccessType
    ReadAccess
    WriteAccess
End Enum
    
Private mstrUserID As String
Private mstrConnectionString As String
Private objEncryption As clsEncryption
Private adcMain As ADODB.Connection

' ## Private declarations
Private rsSecurityModule As ADODB.Recordset
Private conDB As ADODB.Connection

'Abstract   : Initialization logic for this class
Public Sub Init(ByVal ConnectionString As String, Optional ByVal UserID As String)
    
    mstrUserID = UserID
    mstrConnectionString = ConnectionString
    Database.ConnectionString = ConnectionString
    Set objEncryption = New clsEncryption
    
End Sub

Public Property Get UserID() As String
    
    UserID = mstrUserID
    
End Property

Public Property Let IsExpress(value As Boolean)
  modMain.IsExpress = value
End Property

' ##SUMMARY Opens up a connection to the database and populates a recordset
' ##RETURNS Nothing
' ##REMARKS None
' ##EXAMPLEINTRO None
' ##PARAM strUserID Text string that contains the GUID of the user
' ##PARAM strWellID Text string that contains the GUID of the well
' ##PARAM strDBConnection Text string for the database connection
Public Sub OpenModuleSecuritySettings(ByVal strUserID As String, ByVal strWellID As String, ByVal strDBConnection As String)
Dim strSQL As String
    ' ## Open database connection
    Set conDB = New ADODB.Connection
    conDB.ConnectionString = strDBConnection
    conDB.Open
    
    ' ## Create a SQL string using parameterized query
    strSQL = "Select * From tblSecurity_Module Where Sec_User = '" & strUserID & "' AND WellID = '" & strWellID & "' Order By ModuleID"
    
    ' ## Execute the SQL string and populate the recordset
    Set rsSecurityModule = New ADODB.Recordset
    rsSecurityModule.CursorLocation = adUseClient
    rsSecurityModule.CursorType = adOpenStatic
    rsSecurityModule.LockType = adLockBatchOptimistic
    rsSecurityModule.Open strSQL, conDB
End Sub


' ##SUMMARY Closes the connection to the database and the recordset
' ##RETURNS Nothing
' ##REMARKS This should only be called at some point AFTER a call to OpenModuleSecuritySettings.
Public Sub CloseModuleSecuritySettings()
On Error Resume Next
    ' ## Clean up
    rsSecurityModule.Close
    Set rsSecurityModule = Nothing
    conDB.Close
End Sub


' ##SUMMARY Given a module name, checks if the user has read permission.
' ##RETURNS Boolean value. True if user has read access, False otherwise.
' ##REMARKS The user and well are specified in the call to OpenModuleSecuritySettings.
' ##REMARKS The list of module names can be seen in the Select statement in GetStatusByName.
' ##PARAM strModuleName Text string that contains the name of the module.
Public Function GetReadStatusByName(ByVal strModuleName As String) As Boolean
    GetReadStatusByName = GetStatusByName(strModuleName, "READ")
End Function


' ##SUMMARY Given a module name, checks if the user has write permission.
' ##RETURNS Boolean value. True if user has write access, False otherwise.
' ##REMARKS The user and well are specified in the call to OpenModuleSecuritySettings.
' ##REMARKS The list of module names can be seen in the Select statement in GetStatusByName.
' ##PARAM strModuleName Text string that contains the name of the module.
Public Function GetWriteStatusByName(ByVal strModuleName As String) As Boolean
    GetWriteStatusByName = GetStatusByName(strModuleName, "WRITE")
End Function


' ##SUMMARY Given a module name, checks if the user has permission.
' ##RETURNS Boolean value. True if user has access, False otherwise.
' ##REMARKS The user and well are specified in the call to OpenModuleSecuritySettings.
' ##REMARKS The list of module names can be seen in the Select statement.
' ##REMARKS There is a dependency on the function GetStatusByID. Basically, this function
' ##REMARKS helps to make it nice and simple for other parts of the code by letting them
' ##REMARKS use a module name such as "PRESSURE" instead of its GUID.
' ##PARAM strModuleName Text string that contains the name of the module.
' ##PARAM strType Either "READ" or "WRITE" as a String. This indicates the type of access that you are checking.
Private Function GetStatusByName(ByVal strModuleName As String, ByVal strType As String) As Boolean
Dim blnResult As Boolean

    ' ## Initialize the return value
    blnResult = False
    
    ' ## Check for matching module names
    Select Case UCase(strModuleName)
    Case "PRESSURE": blnResult = GetStatusByID("{E36D6E75-46E1-4615-8724-C90D25989B96}", strType)
    Case "LWD": blnResult = GetStatusByID("{E36D6E75-46E1-4615-8724-C90D25989B96}", strType)
    Case "CUTTINGS": blnResult = GetStatusByID("{E222F086-87F1-45E7-9386-71E7B62E95BB}", strType)
    Case "SURVEYS": blnResult = GetStatusByID("{1DD77954-DC15-4BB7-9F97-87C1A396B851}", strType)
    Case "BITDATA": blnResult = GetStatusByID("{B449E3C8-4E1D-4491-BEAB-39D5363A0483}", strType)
    Case "CORING": blnResult = GetStatusByID("{F6B40F94-49AB-4734-92AE-5EBCC1CF522A}", strType)
    Case "DISCUSSIONS": blnResult = GetStatusByID("{B3366174-C58D-4EA0-AC86-829802D1F159}", strType)
    Case "LESSONS": blnResult = GetStatusByID("{32F3ABAA-F281-4C76-B568-A2A8B03334C6}", strType)
    Case "MORNINGREPORT": blnResult = GetStatusByID("{90DBA7E0-173E-4FDF-8C8F-C9574EB7CCFC}", strType)
    Case "PSWC": blnResult = GetStatusByID("{B2C14E76-486A-47BD-A5D7-40961A551D1C}", strType)
    Case "RSWC": blnResult = GetStatusByID("{D872A5A8-63B1-4E18-BE86-DEE1264DD240}", strType)
    Case "EDITWELL":
    ' ## SPECIAL CASE
    If UCase(strType) = "READ" Then
        blnResult = True
    Else
        blnResult = GetStatusByID("{ABBD76CD-A0A6-43E9-BD0D-F9B0FF538AA6}", strType)
    End If
    Case "LOGGING": blnResult = GetStatusByID("{77D23478-8003-4606-A993-E0CDA8AA0DAB}", strType)
    End Select
    
    ' ## Return the result
    GetStatusByName = blnResult
End Function


' ##SUMMARY Given a module ID, checks if the user has permission.
' ##RETURNS Boolean value. True if user has access, False otherwise.
' ##REMARKS The user and well are specified in the call to OpenModuleSecuritySettings.
' ##PARAM strModuleID Text string that contains the module GUID. See table LU_MODULE_NAME
' ##PARAM strType Either "READ" or "WRITE" as a String. This indicates the type of access that you are checking.
Public Function GetStatusByID(ByVal strModuleID As String, ByVal strType As String) As Boolean
Dim blnResult As Boolean
Dim strReadStatus As String
Dim strWriteStatus As String
Dim objEncrypt As New clsEncryption

    ' ## Initialize the return value
    blnResult = False
    
    ' ## Double check that the recordset has been populated first
    If Not rsSecurityModule.BOF And rsSecurityModule.EOF Then
    
        ' ## Move to the very first record
        rsSecurityModule.MoveFirst
        
        ' ## Loop through the recordset module by module until a match or EOF
        Do While Not rsSecurityModule.EOF
            If rsSecurityModule.Fields("ModuleID").value = strModuleID Then
                Select Case UCase(strType)
                Case "READ"
                    strReadStatus = objEncrypt.DecryptBit(rsSecurityModule.Fields("ModuleUserID"), "READ", rsSecurityModule.Fields("ModuleRead"))
                    blnResult = (strReadStatus = "1")
                Case "WRITE"
                    strWriteStatus = objEncrypt.DecryptBit(rsSecurityModule.Fields("ModuleUserID"), "WRITE", rsSecurityModule.Fields("ModuleWrite"))
                    blnResult = (strWriteStatus = "1")
                End Select
                rsSecurityModule.MoveLast
            End If
            
            rsSecurityModule.MoveNext
        Loop
    End If
    
    ' ## Return the result
    GetStatusByID = blnResult
End Function


Private Function GetWriteAccessForWell(ByVal WellId As String) As Long
    
'    Dim adr As ADODB.Recordset
'    Set adr = GetModuleAccessRecordset(WellID)
'    If adr.RecordCount > 0 Then
'        GetWriteAccess = objEncryption.Decrypt(adr("Write_Access"))
'    Else
'        GetWriteAccess = 0
'    End If
'
'    adr.Close
'    Set adr = Nothing
                    
End Function

Private Function GetReadAccessForWell(ByVal WellId As String) As Long
    
'    Dim adr As ADODB.Recordset
'    Set adr = GetModuleAccessRecordset(WellID)
'
'    If adr.RecordCount > 0 Then
'        GetReadAccess = objEncryption.Decrypt(adr("Read_Access"))
'    Else
'        GetReadAccess = 0
'    End If
'
'    adr.Close
'    Set adr = Nothing
    
End Function

'Abstract   : Get module level security for certain user id and user
Private Function GetModuleAccessRecordset(ByVal WellId As String) As ADODB.Recordset
    
    'open connection
    OpenConnection
    
    'create command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    'define command text and parameters
    'cmd.CommandText = SQL_SELECT_WELL_SECURITY
    cmd.Parameters.Append cmd.CreateParameter("UserID", adGUID, adParamInput, , WellId)
    cmd.Parameters.Append cmd.CreateParameter("WellID", adGUID, adParamInput, , WellId)
    cmd.ActiveConnection = adcMain
    
    'get result
    Dim adrResult As ADODB.Recordset
    Set adrResult = New ADODB.Recordset
    adrResult.CursorLocation = adUseClient
    adrResult.LockType = adLockOptimistic
    Set adrResult = cmd.Execute()
    
'    If Not IsCheckSumCorrect(adrResult, "RowCheckSum") Then
'        Err.Raise ERROR_BASE + 100, ERROR_SOURCE, "Check sum for user " + mstrUserID + " And well " + WellID + " is not valid."
'    End If
    
    'clean up
    Set cmd = Nothing
    CloseConnection
        
    'return value
    Set GetModuleAccessRecordset = adrResult
    
End Function

Private Sub OpenConnection()

    Set adcMain = Database.Connection

End Sub

Private Sub CloseConnection()

   Database.CloseConnection

End Sub

Private Sub Class_Terminate()

    CloseConnection
    Set adcMain = Nothing

End Sub
