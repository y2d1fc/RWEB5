VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsADUserCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Represents a collection of Active Directory Users
'Author     : Dany Irawan

Option Explicit

Private Const ERROR_BASE As Long = 30000
Private Const ERROR_SOURCE As String = "ADUserCol"

Private Const DELIMITER As String = "|"
Private Const XML_TAG_USERS_OPEN As String = "<USERS>"
Private Const XML_TAG_USERS_CLOSE As String = "</USERS>"
Private Const XML_TAG_USER_OPEN As String = "<USER>"
Private Const XML_TAG_USER_CLOSE As String = "</USER>"

Private mcol As Collection

Private Sub Class_Initialize()
    'creates the collection when this class is created
    Set mcol = New Collection
End Sub

Public Property Get Item(vntIndexKey As Variant) As clsLogin
    'used when referencing an element in the collection
    'vntIndexKey contains either the Index or Key to the collection,
    'this is why it is declared as a Variant
    'Syntax: Set foo = x.Item(xyz) or Set foo = x.Item(5)
    Set Item = mcol(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcol.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcol.[_NewEnum]
End Property

Public Sub Init(ByRef UserInfos As String)
    
    If Trim$(UserInfos) = "" Then
        Exit Sub
    End If
    
    On Error GoTo ErrorHandler
    
    'remove start and end tags
    Dim strUserInfos As String
    strUserInfos = Replace(UserInfos, XML_TAG_USERS_OPEN, "")
    strUserInfos = Replace(strUserInfos, XML_TAG_USERS_CLOSE, "")
    
    Dim strUsers() As String
    strUsers = Split(strUserInfos, XML_TAG_USER_OPEN)
    
    Dim strUser As Variant, objUser As clsADUser
    For Each strUser In strUsers
        If Trim$(strUser) <> "" Then
            strUser = Replace(strUser, XML_TAG_USER_CLOSE, "")
            Set objUser = New clsADUser
            objUser.Init strUser
            mcol.Add objUser, objUser.UserName
            'mcol.Add objUser, objUser.ToString  'ARS-20120327 - changed collection key into domain\username
        End If
    Next strUser
    
'    Dim strUserInfos() As String
'    strUserInfos = Split(UserInfos, DELIMITER)
'    Dim strUserInfo As Variant, objUser As clsADUser
'    For Each strUserInfo In strUserInfos
'        Set objUser = New clsADUser
'        objUser.Init strUserInfo
'        mcol.Add objUser, objUser.UserName
'    Next strUserInfo
    
    Exit Sub
    
ErrorHandler:
    
    
End Sub

'Abstract   : Return an XML representation of this collection of Active Directory users.
Public Function ToXML() As String
    
    Dim objUser As clsADUser
    For Each objUser In mcol
        
    Next objUser
    
End Function

'Abstract   : Return a string representation of this collection of Active Directory users.
Public Function ToString() As String
    
    ToString = ""
    
    If mcol.Count = 0 Then
        Exit Function
    End If
    
    Dim objUser As clsADUser, strTemp As String
    strTemp = XML_TAG_USERS_OPEN
    For Each objUser In mcol
        strTemp = strTemp + XML_TAG_USER_OPEN + objUser.ToString() + XML_TAG_USER_CLOSE
    Next objUser
    strTemp = strTemp + XML_TAG_USERS_CLOSE
    
    ToString = strTemp
    
End Function

'Abstract   : Add an instance of clsLogin to collection.
Public Function Add(ByRef User As clsADUser, Optional sKey As String) As clsADUser

    'check for existence
    Dim objUser As clsADUser
    For Each objUser In mcol
        If objUser.ToString = User.ToString Then
            Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Active Directory user is already in the list."
        End If
    Next objUser
    
    'set the properties passed into the method
    If Len(sKey) = 0 Then
        mcol.Add User
    Else
        mcol.Add User, sKey
    End If

    'return the object created
    Set Add = User

End Function

'Abstract   : Remove an instance of clsLogin from collection.
Public Sub Remove(vntIndexKey As Variant)
    'used when removing an element from the collection
    'vntIndexKey contains either the Index or Key, which is why
    'it is declared as a Variant
    'Syntax: x.Remove(xyz)


    mcol.Remove vntIndexKey
End Sub

Private Sub Class_Terminate()
    'destroys collection when this class is terminated
    Set mcol = Nothing
End Sub
