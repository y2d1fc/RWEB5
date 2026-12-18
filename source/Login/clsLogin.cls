VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Represents an R-WEB user

Option Explicit

Private mUserName As String
Private mUserLevel As Integer
Private mUserID As String
Private mstrPassword As String
Private mstrRemarks As String
Private mdtmDateCreated As Date
Private mLoginSucceeded As Boolean
Private mErrorMsg As String
Private mConnectionString As String
Private mModuleSecurity As clsModuleSecurity
Private mobjSecurityLevel As clsSecurityLevel
Private mobjWellModuleAccess As Collection  'module access for this user for wells
Private mblnIsDirty As Boolean
Private mobjActiveDirectoryUsers As clsADUserCol
Private mobjUserPermissionAccessCol As clsUserPermissionAccesCol
Private mlngUserAccess As Long

Private blnWellModuleSecurityChanges As Boolean
Private colAllGroupedPermissions As Collection
Private mblnIsDataCorrupted As Boolean
'

Public Sub Login()

    'get current user and domain info
    Dim strWindowsLogon As String
    strWindowsLogon = ActiveDirectoryLib.GetCurrentFullyQualifiedUser()
    
    If strWindowsLogon <> "" Then
        
        Dim objSecurityManager As clsSecurityManager, objUsers As clsLoginCol
        Set objSecurityManager = New clsSecurityManager
        Set objUsers = objSecurityManager.GetRWebLogin(strWindowsLogon)
        
    End If
    
    Dim frm As frmLogin
    Set frm = New frmLogin
    frm.Init objUsers
    
    'Load frmLogin
    'frmLogin.Init objUsers
    With frm
        .ConnectionString = mConnectionString
        .User = mUserName
        .UserLevel = mUserLevel
        .Show vbModal
        If .LoginSucceeded Then

            SetLoginSucceededParam .LoggedInUser
            
            If .ChangePassword Then
            
                Dim frmChgPwd As frmChangePW
                Set frmChgPwd = New frmChangePW
                frmChgPwd.Init .LoggedInUser
                frmChgPwd.Show vbModal
                Set frmChgPwd = Nothing
'                Load frmChangePW
'                Set frmChangePW.cnn = .cnn
'                frmChangePW.UserID = .UserID
'                frmChangePW.Show vbModal
            End If
        Else
            mLoginSucceeded = False
            mErrorMsg = .LoginErrorMsg
        End If
    End With
    
    'Unload frmLogin
    Set frm = Nothing
  
End Sub

Private Sub SetLoginSucceededParam(ByRef User As clsLogin)

    mLoginSucceeded = True
    mErrorMsg = ""
    mUserName = User.User
    mUserLevel = User.SecurityLevel.SecurityLevel
    mUserID = User.UserID
    Set mobjSecurityLevel = User.SecurityLevel
    Me.UserAccess = User.UserAccess
    
End Sub

Public Property Get User() As String
    User = mUserName
End Property

Public Property Let User(ByVal vNewValue As String)
    mUserName = vNewValue
End Property

Public Property Get UserLevel() As String
    UserLevel = mUserLevel
End Property

Public Property Let UserLevel(ByVal Value As String)
    mUserLevel = Value
End Property

Public Property Get UserID() As String
    UserID = mUserID
End Property

Public Property Let UserID(ByVal Value As String)
    mUserID = Value
End Property

Public Property Get Password() As String
    Password = mstrPassword
End Property

Public Property Let Password(ByVal Value As String)
    mstrPassword = Value
End Property

Public Property Get DateCreated() As Date
    DateCreated = mdtmDateCreated
End Property

Public Property Let DateCreated(ByVal Value As Date)
    mdtmDateCreated = Value
End Property

Public Property Get Remarks() As String
    Remarks = mstrRemarks
End Property

Public Property Let Remarks(ByVal Value As String)
    mstrRemarks = Value
End Property

Public Property Get UserAccess() As Long
    UserAccess = mobjUserPermissionAccessCol.GetAccess()
End Property

Public Property Let UserAccess(ByVal Value As Long)
    mobjUserPermissionAccessCol.SetAccess Value
End Property

Public Property Get UserPermissionAccessCol() As clsUserPermissionAccesCol
    Set UserPermissionAccessCol = mobjUserPermissionAccessCol
End Property

Public Property Get CheckSum() As Long
    
    Dim strTemp As String
    strTemp = Trim$(SecurityLevel.LevelName) + _
        Format$(mdtmDateCreated, "yyyyMMdd") + _
        Trim$(mUserName) + _
        CStr(SecurityLevel.SecurityLevel) + _
        Trim$(mstrPassword) + _
        Trim$(mstrRemarks) + _
        Trim$(mobjActiveDirectoryUsers.ToString) + _
        CStr(mobjUserPermissionAccessCol.GetCheckSumPermission())
    CheckSum = objEncryption.CalculateCheckSum(strTemp)
        
End Property

Public Property Get ConnectionString() As String
    ConnectionString = mConnectionString
End Property

Public Property Let ConnectionString(ByVal vNewValue As String)
    mConnectionString = vNewValue
End Property

Public Property Get LoginSucceeded() As Boolean
    LoginSucceeded = mLoginSucceeded
End Property

Public Property Get ErrorMsg() As String
    ErrorMsg = mErrorMsg
End Property

Public Property Get SecurityLevel() As clsSecurityLevel
    Set SecurityLevel = mobjSecurityLevel
End Property

Public Property Let SecurityLevel(ByRef Value As clsSecurityLevel)
    
    Dim blnLevelChanged As Boolean
    blnLevelChanged = IsSecurityLevelChanged(Value)
    Set mobjSecurityLevel = Value
    
    If blnLevelChanged Or Trim$(mUserID) = "" Then
        Dim obj As clsModuleAccessCol
        For Each obj In mobjWellModuleAccess
            obj.SetDefaultPermissions mobjSecurityLevel
        Next obj
        
        SetDefaultPermissions
    End If
    
End Property

Public Property Set SecurityLevel(ByRef Value As clsSecurityLevel)
    
    Me.SecurityLevel = Value
    
End Property

Private Sub Class_Initialize()

    mUserName = ""
    mUserID = ""
    mUserLevel = 0
    mLoginSucceeded = False
    mErrorMsg = "Not Logged in."
    mConnectionString = Database.ConnectionString
    mdtmDateCreated = Now
    
    Set mobjWellModuleAccess = New Collection
    Set mobjActiveDirectoryUsers = New clsADUserCol
    Set mobjUserPermissionAccessCol = New clsUserPermissionAccesCol
    mobjUserPermissionAccessCol.User = Me
    
End Sub

Public Property Get WellModuleAccess() As Collection
    Set WellModuleAccess = mobjWellModuleAccess
End Property

Friend Property Get IsDataCorrupted() As Boolean
   IsDataCorrupted = mblnIsDataCorrupted
End Property

Friend Property Let IsDataCorrupted(ByVal Value As Boolean)
   mblnIsDataCorrupted = Value
End Property

Friend Function GetGroupedWellModuleSecurity(Optional blnRefresh As Boolean = True) As Collection
    
    Dim blnNeedRefresh As Boolean
    blnNeedRefresh = True ' (colAllGroupedPermissions Is Nothing) Or (blnWellModuleSecurityChanges)
    
    If blnRefresh Then
        'Dim colAllGroupedPermissions As Collection
        Set colAllGroupedPermissions = New Collection
        
        Dim objPermissions As clsModuleAccessCol, strKey As Variant
        Dim colGroupedPermissions As Collection
        For Each objPermissions In mobjWellModuleAccess
            strKey = "KEY:" + CStr(objPermissions.GetReadAccess()) + CStr(objPermissions.GetWriteAccess())
            If objPermissions.WellId = "" Then 'use new group for future well
                strKey = strKey + "FUTURE_WELLS"
            End If
            Set colGroupedPermissions = GetPermissions(colAllGroupedPermissions, strKey)
            If colGroupedPermissions Is Nothing Then
                Set colGroupedPermissions = New Collection
                colAllGroupedPermissions.Add colGroupedPermissions, strKey
            End If
            colGroupedPermissions.Add objPermissions
        Next objPermissions
    End If
    
    Set GetGroupedWellModuleSecurity = colAllGroupedPermissions

End Function

Private Function GetPermissions(ByRef GroupedPermissions As Collection, ByVal Key As Variant) As Collection
    
    On Error GoTo ErrorHandler
    
    Dim col As Collection
    Set col = GroupedPermissions(Key)
    Set GetPermissions = col
    
    Exit Function
    
ErrorHandler:
    
    Set GetPermissions = Nothing
    
End Function

Public Property Set WellModuleAccess(ByRef Value As Collection)
    Set mobjWellModuleAccess = Value
End Property

Public Property Let WellModuleAccess(ByRef Value As Collection)
    Set mobjWellModuleAccess = Value
End Property

Public Property Get ActiveDirectoryUser() As clsADUserCol
    Set ActiveDirectoryUser = mobjActiveDirectoryUsers
End Property

Public Property Set ActiveDirectoryUser(ByRef Value As clsADUserCol)
    Set mobjActiveDirectoryUsers = Value
End Property

Public Property Let ActiveDirectoryUser(ByRef Value As clsADUserCol)
    Set mobjActiveDirectoryUsers = Value
End Property

'Abstract   : Set this user's read access for all modules and all selected wells.
Public Sub SetAggregateReadAccess(ByVal Access As Boolean)
    
    Utility.SetAggregateReadAccess mobjWellModuleAccess, Access
    
End Sub

'Abstract   : Set this user's write access for all modules and all selected wells.
Public Sub SetAggregateWriteAccess(ByVal Access As Boolean)
    
    Utility.SetAggregateWriteAccess mobjWellModuleAccess, Access
    
End Sub

'Abstract   : Get aggregated read access for selected wells and all modules for this user.
Public Function GetAggregateReadAccess() As AggregateAccessStatus
    
    GetAggregateReadAccess = Utility.GetAggregateReadAccess(mobjWellModuleAccess)
    
End Function

'Abstract   : Get aggregated write access for selected wells and all modules for this user.
Public Function GetAggregateWriteAccess() As AggregateAccessStatus
    
    GetAggregateWriteAccess = Utility.GetAggregateWriteAccess(mobjWellModuleAccess)
    
End Function

'Abstract   : Set this user's read access for certain module and all selected wells.
Public Sub SetAggregateModuleReadAccess(ByRef Module As clsModule, ByVal Access As Boolean)
    
    Utility.SetAggregateModuleReadAccess mobjWellModuleAccess, Module, Access

End Sub

'Abstract   : Set this user's write access for certain module and all selected wells.
Public Sub SetAggregateModuleWriteAccess(ByRef Module As clsModule, ByVal Access As Boolean)
    
    Utility.SetAggregateModuleWriteAccess mobjWellModuleAccess, Module, Access
    
End Sub

'Abstract   : Get this user's aggregated read access for certain module and all selected wells.
Public Function GetAggregateModuleReadAccess(ByRef Module As clsModule) As AggregateAccessStatus
    
    GetAggregateModuleReadAccess = Utility.GetAggregateModuleReadAccess(mobjWellModuleAccess, Module)
    
End Function

'Abstract   : Get this user's aggregated write access for certain module and all selected wells.
Public Function GetAggregateModuleWriteAccess(ByRef Module As clsModule) As AggregateAccessStatus
    
    GetAggregateModuleWriteAccess = Utility.GetAggregateModuleWriteAccess(mobjWellModuleAccess, Module)
    
End Function

Public Function GetWellModuleAccess(ByVal WellId As String) As clsModuleAccessCol
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.WellId = WellId Then
            Set GetWellModuleAccess = obj
            Exit Function
        End If
    Next obj
    
End Function

Public Function IsDirty() As Boolean
    
    If mblnIsDirty Then
        IsDirty = True
        Exit Function
    End If
    
    IsDirty = False
    
End Function

'Abstract   : Set default permission for this user based on his security level.
'TODO: Duplicate records in well security table handling
Public Sub SetDefaultWellPermissions(ByRef Wells As Collection)
    
    Dim strWell As Variant, objModuleAccessCol As clsModuleAccessCol
    For Each strWell In Wells
        Set objModuleAccessCol = New clsModuleAccessCol
        objModuleAccessCol.WellId = strWell
        objModuleAccessCol.WellName = Utility.GetWellName(strWell)
        objModuleAccessCol.User = Me
        objModuleAccessCol.SetDefaultPermissions Me.SecurityLevel
        'TODO: skip if module access exist for this user + well
        If Not IsWellPermissionExist(mobjWellModuleAccess, strWell) Then
            '//mobjWellModuleAccess.Add objModuleAccessCol, strWell
            AddModuleAccessCol objModuleAccessCol, strWell
        End If
    Next strWell
    
End Sub

Private Function IsWellPermissionExist(ByRef WellPermissions As Collection, ByVal WellId As String) As Boolean
    
    Dim obj As clsModuleAccessCol
    For Each obj In WellPermissions
        If obj.WellId = WellId Then
            IsWellPermissionExist = True
            Exit Function
        End If
    Next obj
    
    IsWellPermissionExist = False
    
End Function

Private Function IsSecurityLevelChanged(ByRef SecurityLevel As clsSecurityLevel) As Boolean
    
    If Not mobjSecurityLevel Is Nothing Then
        If mobjSecurityLevel.LevelName <> SecurityLevel.LevelName Then
            IsSecurityLevelChanged = True
            Exit Function
        End If
    End If
    
    IsSecurityLevelChanged = False
    
End Function

'Abstract   : Check whether this user has read access at least to one module for one well.
Public Function CanRead() As Boolean
    
    CanRead = False
    
    If mobjSecurityLevel Is Nothing Then
        Exit Function
    End If
    
    Dim objModuleAccessCol As clsModuleAccessCol, objModuleAccess As clsModuleAccess
    For Each objModuleAccessCol In mobjWellModuleAccess
        For Each objModuleAccess In objModuleAccessCol
            If mobjSecurityLevel.CanRead(objModuleAccess.Module) Then
                CanRead = True
                Exit Function
            End If
        Next objModuleAccess
    Next objModuleAccessCol
    
End Function

'Abstract   : Check whether this user has write access at least to one module for one well.
Public Function CanWrite() As Boolean
    
    CanWrite = False
    
    If mobjSecurityLevel Is Nothing Then
        Exit Function
    End If
    
    Dim objModuleAccessCol As clsModuleAccessCol, objModuleAccess As clsModuleAccess
    For Each objModuleAccessCol In mobjWellModuleAccess
        For Each objModuleAccess In objModuleAccessCol
            If mobjSecurityLevel.CanWrite(objModuleAccess.Module) Then
                CanWrite = True
                Exit Function
            End If
        Next objModuleAccess
    Next objModuleAccessCol
    
End Function

'Abstract   : Refresh all permissions.
Public Sub Refresh()
    'TODO:
End Sub

'Abstract   : Get read access for this user and certain well.
Public Function CanReadModule(ByVal WellId As String, ByVal Module As Module) As Boolean
    
    Dim objModuleAccessCol As clsModuleAccessCol
    Set objModuleAccessCol = GetModuleAccessCollection(WellId)
    If objModuleAccessCol Is Nothing Then
        Exit Function
    End If
    Dim objModuleCol As clsModuleCol
    Set objModuleCol = New clsModuleCol
    Dim objModule As clsModule
    Set objModule = objModuleCol.GetModule(Module)
    CanReadModule = objModuleAccessCol.GetModuleReadAccess(objModule)
    
End Function

'Abstract   : Get read access for this user and certain well.
Public Function CanWriteModule(ByVal WellId As String, ByVal Module As Module)
    
    Dim objModuleAccessCol As clsModuleAccessCol
    Set objModuleAccessCol = GetModuleAccessCollection(WellId)
    If objModuleAccessCol Is Nothing Then
        Exit Function
    End If
    Dim objModuleCol As clsModuleCol
    Set objModuleCol = New clsModuleCol
    Dim objModule As clsModule
    Set objModule = objModuleCol.GetModule(Module)
    CanWriteModule = objModuleAccessCol.GetModuleWriteAccess(objModule)
    
End Function

Public Sub GetPermissionsForAllWells()
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = New clsSecurityManager
    objSecMngr.PopulateUserWellAccess Me
    
End Sub

Public Sub GetPermissionsForWells(ByRef WellId As Collection)
    
    Dim colTemp As Collection
    Set colTemp = New Collection
    colTemp.Add Me, Me.UserID
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = New clsSecurityManager
    objSecMngr.PopulateWellAccess colTemp, WellId
    
End Sub

Private Function GetModuleAccessCollection(ByVal WellId As String) As clsModuleAccessCol
    
    If mobjWellModuleAccess.Count = 0 Then
        Dim objSecMngr As clsSecurityManager
        Set objSecMngr = New clsSecurityManager
        objSecMngr.PopulateUserWellAccess Me
    End If
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.WellId = WellId Then
            Set GetModuleAccessCollection = obj
            Exit Function
        End If
    Next obj
    
    Set GetModuleAccessCollection = Nothing
    
End Function

Public Sub AddDefaultWellPermission(ByRef WellId As String)
    
    Dim obj As clsModuleAccessCol, blnIsNew As Boolean
    Set obj = Me.GetWellModuleAccess(WellId)
    If obj Is Nothing Then
        blnIsNew = True
        Set obj = New clsModuleAccessCol
    End If
    
    'TODO: Assign user to this collection somehow make thing slows..
    'Find a way to improve performance!!!
    With obj
        .WellId = WellId
        .WellName = Utility.GetWellName(WellId)
        .User = Me
        .SetAggregateReadAccess False
        .SetAggregateWriteAccess False
    End With
    
    If blnIsNew Then
        '//mobjWellModuleAccess.Add obj
        AddModuleAccessCol obj
    End If
    
End Sub

Private Sub AddModuleAccessCol(ByRef objModuleAccessCol As clsModuleAccessCol, Optional Key As Variant)
         
    'Don't worry for order if this is first member or future wells (always the last one added)
    If mobjWellModuleAccess.Count = 0 Or objModuleAccessCol.WellId = "" Then
        If IsMissing(Key) Then
            mobjWellModuleAccess.Add objModuleAccessCol
        Else
            mobjWellModuleAccess.Add objModuleAccessCol, Key
        End If
        Exit Sub
    End If
    
    Dim i As Integer, obj As clsModuleAccessCol
    For i = 1 To mobjWellModuleAccess.Count
        Set obj = mobjWellModuleAccess(i)
        If obj.WellId = "" Or objModuleAccessCol.WellName < obj.WellName Then
            If IsMissing(Key) Then
                mobjWellModuleAccess.Add objModuleAccessCol, , i
            Else
                mobjWellModuleAccess.Add objModuleAccessCol, Key, i
            End If
            Exit Sub
        End If
    Next i
    
    'Reach this line, object hasn't been added to collection
    If IsMissing(Key) Then
        mobjWellModuleAccess.Add objModuleAccessCol
    Else
        mobjWellModuleAccess.Add objModuleAccessCol, Key
    End If
    
End Sub

Public Sub AddWellPermission(ByVal WellId As String)
    
    Dim objPermissions As clsModuleAccessCol
    Set objPermissions = GetModuleAccessCollection(WellId)
    
    If objPermissions Is Nothing Then
        Dim objSecMngr As clsSecurityManager
        Set objSecMngr = New clsSecurityManager
        objSecMngr.PopulateUserWellAccess Me
    End If

End Sub

Public Sub RemoveWellPermission(ByVal WellId As String)
    
    If mobjWellModuleAccess Is Nothing Then
        Exit Sub
    End If
    
    Dim lngMax As Long, i As Long, objPermissions As clsModuleAccessCol
    lngMax = mobjWellModuleAccess.Count
    
    For i = 1 To lngMax
        Set objPermissions = mobjWellModuleAccess.Item(i)
        If objPermissions.WellId = WellId Then
            mobjWellModuleAccess.Remove i
            Exit For
        End If
    Next i
    
End Sub

Friend Sub CopyTo(ByRef objLogin As clsLogin)
    
    'Create new instance of clsLogin
    If objLogin Is Nothing Then
        Set objLogin = New clsLogin
    End If
    
    'Copy value
    objLogin.User = Me.User
    objLogin.UserID = Me.UserID
    objLogin.DateCreated = Me.DateCreated
    objLogin.Password = Me.Password
    objLogin.Remarks = Me.Remarks
    
    If Not Me.SecurityLevel Is Nothing Then
        Dim objSecLevel As clsSecurityLevel
        Set objSecLevel = New clsSecurityLevel
        objSecLevel.SecurityLevel = Me.SecurityLevel.SecurityLevel
        objLogin.SecurityLevel = objSecLevel
    
        Set objLogin.WellModuleAccess = New Collection
        Dim objPermissions As clsModuleAccessCol, obj As clsModuleAccessCol
        For Each obj In Me.WellModuleAccess
            Set objPermissions = New clsModuleAccessCol
            objPermissions.User = objLogin
            objPermissions.WellId = obj.WellId
            objPermissions.SetReadAccess obj.GetReadAccess()
            objPermissions.SetWriteAccess obj.GetWriteAccess()
            objLogin.WellModuleAccess.Add objPermissions
        Next obj
    End If
    
    Set objLogin.ActiveDirectoryUser = New clsADUserCol
    Dim objADUser As clsADUser, objNewADUser As clsADUser
    For Each objADUser In Me.ActiveDirectoryUser
        Set objNewADUser = New clsADUser
        objNewADUser.UserName = objADUser.UserName
        objNewADUser.PDC = objADUser.PDC
        objLogin.ActiveDirectoryUser.Add objNewADUser, objNewADUser.UserName
        'objLogin.ActiveDirectoryUser.Add objNewADUser, objNewADUser.ToString        'ARS-20120327 - changed key into domain\username
    Next objADUser
    
    If Not Me.SecurityLevel Is Nothing Then
        objLogin.UserPermissionAccessCol.SetAccess Me.UserPermissionAccessCol.GetAccess()
    End If
    
End Sub

Friend Function GetFullPermissions() As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateWriteAccess() = All Then
            col.Add obj
        End If
    Next obj
    
    Set GetFullPermissions = col
    
End Function

Friend Function GetReadAllAndNoWritePermissions() As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateReadAccess() = All Then
            If obj.GetAggregateWriteAccess() = None Then
                col.Add obj
            End If
        End If
    Next obj
    
    Set GetReadAllAndNoWritePermissions = col
    
End Function

Friend Function GetNoPermissions() As Collection

    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateReadAccess() = None Then
            col.Add obj
        End If
    Next obj
    
    Set GetNoPermissions = col
    
End Function

Friend Function GetMixedPermissions() As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateReadAccess() = Mixed Then
            If obj.GetAggregateWriteAccess() = Mixed Then
                col.Add obj
            End If
        End If
    Next obj
    
    Set GetMixedPermissions = col
    
End Function

Friend Function GetReadMixedAndNoWritePermissions() As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateReadAccess() = Mixed Then
            If obj.GetAggregateWriteAccess() = None Then
                col.Add obj
            End If
        End If
    Next obj
    
    Set GetReadMixedAndNoWritePermissions = col
    
End Function

Friend Function GetReadAllAndMixedWritePermissions() As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim obj As clsModuleAccessCol
    For Each obj In mobjWellModuleAccess
        If obj.GetAggregateReadAccess() = All Then
            If obj.GetAggregateWriteAccess() = Mixed Then
                col.Add obj
            End If
        End If
    Next obj
    
    Set GetReadAllAndMixedWritePermissions = col
    
End Function

Public Function HasAccess(ByRef UserPermission As UserPermission) As Boolean
    
    HasAccess = mobjUserPermissionAccessCol.GetUserPermissionAccess(UserPermission)
    
End Function

Public Sub SetDefaultPermissions()
    
    If mobjUserPermissionAccessCol Is Nothing Then
        Exit Sub
    End If
    
    If mobjSecurityLevel Is Nothing Then
        Exit Sub
    End If
    
    Dim obj As clsUserPermissionAccess
    For Each obj In mobjUserPermissionAccessCol
        obj.HasAccess = mobjSecurityLevel.CanAccess(obj.UserPermission)
    Next obj
    
End Sub
