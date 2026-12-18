VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Login"
   ClientHeight    =   5070
   ClientLeft      =   6900
   ClientTop       =   4380
   ClientWidth     =   4530
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   3
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRWEBLogin 
      Height          =   2325
      Left            =   30
      TabIndex        =   8
      Top             =   2730
      Width           =   4485
      Begin VB.TextBox txtUserName 
         Height          =   315
         Left            =   1320
         MaxLength       =   16
         TabIndex        =   0
         Top             =   480
         Width           =   2925
      End
      Begin VB.TextBox txtPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1320
         MaxLength       =   8
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   840
         Width           =   2925
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "&Cancel"
         Height          =   372
         Left            =   2010
         TabIndex        =   4
         Top             =   1560
         Width           =   1125
      End
      Begin VB.CommandButton cmdLogin 
         Caption         =   "&Login"
         Default         =   -1  'True
         Height          =   372
         Left            =   3210
         TabIndex        =   3
         Top             =   1560
         Width           =   1125
      End
      Begin VB.CheckBox chkChangePW 
         Caption         =   "Change Password"
         Height          =   195
         Left            =   270
         TabIndex        =   2
         Top             =   1320
         Width           =   1635
      End
      Begin VB.Label Label1 
         Caption         =   "User Name:"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   510
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Password:"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   900
         Width           =   975
      End
   End
   Begin VB.Frame fraWindowsUser 
      BorderStyle     =   0  'None
      Height          =   2325
      Left            =   15
      TabIndex        =   6
      Top             =   360
      Width           =   4485
      Begin TrueDBGrid80.TDBGrid tdgWindowsUser 
         Height          =   1935
         Left            =   165
         TabIndex        =   5
         Top             =   180
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   3413
         _LayoutType     =   4
         _RowHeight      =   38
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   16
         Columns(2)._MaxComboItems=   5
         Columns(2).ValueItems(0)._DefaultItem=   0
         Columns(2).ValueItems(0).Value=   "1"
         Columns(2).ValueItems(0).Value.vt=   8
         Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAAJ4CAABCTZ4CAAAAAAAANgAAACgAAAAOAAAADgAAAAEAGAAAAAAAaAIAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAACEtoQQcRAQcRAYcRgYcRgYeRgYeRgQeRAIhggIeQgIeQgAeQAAcQCEtoQAABCGECGOISmW"
         Columns(2).ValueItems(0).DisplayValue(2)=   "KTGWMSmWKSmWKSmeKSGeIRimGBCmEAimCACeAACWAABxAAAAGI4YKZYpOZ45OZ45OZ45OaY5pdel"
         Columns(2).ValueItems(0).DisplayValue(3)=   "////Ia4hGLYYELYQCK4IAJ4AAHkAAAAhliE5njlCpkJKpkpCpkJCpkL///////////8htiEYthgI"
         Columns(2).ValueItems(0).DisplayValue(4)=   "tggIpggAeQAAACmWKUKmQkqmSlKmUkqmSkKmQkKuQv///////////xi2GBCuEBCmEAiGCAAAMZ4x"
         Columns(2).ValueItems(0).DisplayValue(5)=   "SqZKUq5SUq5SSq5KSqZKQq5COa45////////////GK4YGKYYEIYQAABCnkJSrlL/////////////"
         Columns(2).ValueItems(0).DisplayValue(6)=   "//////////////////////////8hniEYhhgAAEKmQlquWv//////////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(7)=   "/////////yGeIRiGGAAAUqZSY7ZjY65jWq5aUqZSSqZKQp5CMZ4x////////////IZ4hKZYpIXkh"
         Columns(2).ValueItems(0).DisplayValue(8)=   "AABSrlJrtmtrtmtarlpSrlJKpkpCnkL///////////8plikpnikplikheSEAAFquWnu+e3O+c2O2"
         Columns(2).ValueItems(0).DisplayValue(9)=   "Y1quWlKmUv///////////zGeMTGeMTGeMTGWMSF5IQAAa7ZrjMeMhMeEc7Zza7ZrY65jtd+1////"
         Columns(2).ValueItems(0).DisplayValue(10)=   "SqZKSqZKQqZCOZ45MZYxGHkYAAB7vnucz5yMx4x7vntzvnNrtmtjtmNjtmNarlpSrlJKpkpCpkIx"
         Columns(2).ValueItems(0).DisplayValue(11)=   "ljEYeRgAALXftXO+c2u2a1quWlKuUlKmUkqmSkqmSkKmQkKmQjmeOTGeMSGOIYy+jAAA"
         Columns(2).ValueItems(0).DisplayValue.vt=   9
         Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems.Count=   1
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1296"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerStyle=0"
         Splits(0)._ColumnProps(3)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(4)=   "Column(0)._WidthInPix=1244"
         Splits(0)._ColumnProps(5)=   "Column(0).AllowSizing=0"
         Splits(0)._ColumnProps(6)=   "Column(0)._ColStyle=8196"
         Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=4313"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerStyle=0"
         Splits(0)._ColumnProps(12)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._WidthInPix=4260"
         Splits(0)._ColumnProps(14)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=8212"
         Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(2).Width=1323"
         Splits(0)._ColumnProps(19)=   "Column(2).DividerStyle=0"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1270"
         Splits(0)._ColumnProps(22)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=17"
         Splits(0)._ColumnProps(24)=   "Column(2).FetchStyle=1"
         Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
         BorderStyle     =   0
         ColumnHeaders   =   0   'False
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29,.bgcolor=&H8000000F&"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=41,.parent=2,.namedParent=43"
         _StyleDefs(17)  =   "FilterBarStyle:id=44,.parent=1,.namedParent=46"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=42,.parent=41"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=45,.parent=44"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11,.alignment=3,.locked=-1"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12,.alignment=3"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13,.alignment=3"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11,.alignment=3,.valignment=2"
         _StyleDefs(35)  =   ":id=28,.locked=-1"
         _StyleDefs(36)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12,.alignment=3"
         _StyleDefs(37)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13,.alignment=3"
         _StyleDefs(38)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(2).Style:id=40,.parent=11,.alignment=2,.valignment=2,.locked=0"
         _StyleDefs(40)  =   ":id=40,.bold=-1,.fontsize=1800,.italic=0,.underline=0,.strikethrough=0"
         _StyleDefs(41)  =   ":id=40,.charset=0"
         _StyleDefs(42)  =   ":id=40,.fontname=Tahoma"
         _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12,.alignment=3"
         _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
         _StyleDefs(46)  =   "Named:id=29:Normal"
         _StyleDefs(47)  =   ":id=29,.parent=0"
         _StyleDefs(48)  =   "Named:id=30:Heading"
         _StyleDefs(49)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(50)  =   ":id=30,.wraptext=-1"
         _StyleDefs(51)  =   "Named:id=31:Footing"
         _StyleDefs(52)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(53)  =   "Named:id=32:Selected"
         _StyleDefs(54)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(55)  =   "Named:id=33:Caption"
         _StyleDefs(56)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(57)  =   "Named:id=34:HighlightRow"
         _StyleDefs(58)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(59)  =   "Named:id=35:EvenRow"
         _StyleDefs(60)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(61)  =   "Named:id=36:OddRow"
         _StyleDefs(62)  =   ":id=36,.parent=29"
         _StyleDefs(63)  =   "Named:id=43:RecordSelector"
         _StyleDefs(64)  =   ":id=43,.parent=30"
         _StyleDefs(65)  =   "Named:id=46:FilterBar"
         _StyleDefs(66)  =   ":id=46,.parent=29"
      End
   End
   Begin VB.Label lblWelcome 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   210
      TabIndex        =   7
      Top             =   60
      Width           =   4275
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LoginSucceeded As Boolean
Public LoginErrorMsg As String
Public ChangePassword As Boolean
Public User As String
Public UserLevel As Integer
Public UserID As String
Public ConnectionString As String
Public cnn As ADODB.Connection

Private mobjUsers As clsLoginCol
Private mobjLoggedInUser As clsLogin
'

Public Sub Init(ByRef Users As clsLoginCol)
    
    Set mobjUsers = Users
    
End Sub

Public Property Get LoggedInUser() As clsLogin
    Set LoggedInUser = mobjLoggedInUser
End Property

Private Sub cmdCancel_Click()
    LoginSucceeded = False
    LoginErrorMsg = "Login request cancelled by user"
    'Me.Visible = False
    Set mobjLoggedInUser = Nothing
    Unload Me
End Sub


Private Sub cmdLogin_Click()
   
    On Error GoTo ErrorHandler
    
    If Trim$(txtPassword.Text) = "" Then
        MsgBox "Please enter a password.", vbExclamation
        txtPassword.SetFocus
        Exit Sub
    End If
    
    Dim objSecurityManager As clsSecurityManager, objUser As clsLogin
    Set objSecurityManager = New clsSecurityManager
    Set objUser = objSecurityManager.GetUserByName(Trim$(txtUserName.Text))
    
    Dim blnIsGranted As Boolean
    If Not objUser Is Nothing Then
        If objUser.Password = Trim$(txtPassword.Text) Then
            blnIsGranted = True
        End If
    End If
    
    If blnIsGranted Then
        If Not objSecurityManager.AreAllWellPermissionsCheckSumCorrect(objUser) Then
            Err.Raise vbObjectError + 20000 + 600, "Login", "User login data is corrupted."
        End If
        LoginSucceeded = True
        Set mobjLoggedInUser = objUser
        SetLoginParameter objUser
    Else
        LoginSucceeded = False
        MsgBox "Invalid username/password combination.", vbCritical + vbOKOnly
        txtUserName.SetFocus
    End If
    
    'If LoginSucceeded Then Me.Visible = False
    If LoginSucceeded Then
        Unload Me
    End If
    
    Exit Sub
    
ErrorHandler:
    
   ' If Err.Number = -2147200904# Then 'check sum error
  '      Err.Raise Err.Number, "Login", "Security Exception: The security settings for your user account have been modified by a third party. R-WEB will now close."
   ' Else
    If Err.Number <> vbObjectError + 20000 + 600 Then
        MsgBox Err.Description, vbCritical
    Else
        LoginErrorMsg = Err.Description
        LoginSucceeded = False
        Unload Me
    End If
   ' End If
    
End Sub

'New parameterized query for avoiding SQL Injection attacks.
'## To prevent SQL Injection security holes, we do
'## not reference directly what has been input by
'## the user but actually check it first for safety
'## and only refer to the safe version.
'## A SQL Injection would be (without surrounding quotes): "X' OR 'A' = 'A"
'## By removing space characters and equals (=) characters
'## we can plug this security hole.
Private Sub ParameterizedQueryLogin()
Dim rs As ADODB.Recordset
Dim sSQL As String

    On Error GoTo err_handler
           
    Dim objCon As ADODB.Connection
    Set objCon = New ADODB.Connection
    objCon.ConnectionString = ConnectionString
    objCon.Open
    
    Dim objCmd As ADODB.Command
    Set objCmd = New ADODB.Command
    
    '## Create the SQL query
    sSQL = "SELECT sec_User, sec_Level, sec_UserName, sec_Password " _
        & " FROM tblSecurity_User " _
        & " WHERE sec_Username = ?" _
        & " AND sec_Password = ?"
    
    ' ## Add the main SQL query to the command object
    objCmd.CommandText = sSQL
    objCmd.ActiveConnection = objCon
    
    ' ## Add the username parameter
    Dim prmUser As ADODB.Parameter
    Set prmUser = objCmd.CreateParameter("Param1", adChar, adParamInput, 16, txtUserName.Text)
    objCmd.Parameters.Append prmUser
    
    ' ## Add the password parameter with simple encryption
    Dim prmPwd As ADODB.Parameter
    Dim strEncryptedPwd As String
    Dim objEncrypt As New clsEncryption
    strEncryptedPwd = objEncrypt.EncryptDecryptSameSize(txtPassword.Text)
    Set prmPwd = objCmd.CreateParameter("Param2", adChar, adParamInput, 16, strEncryptedPwd)
    objCmd.Parameters.Append prmPwd
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    Set rs = objCmd.Execute()
    
       
    ' If a match is found set login properties
    If Not (rs.EOF And rs.BOF) Then
        LoginSucceeded = True
        User = rs![Sec_UserName]
        UserLevel = rs![sec_Level]
        UserID = rs![Sec_User]
    Else
        LoginSucceeded = False
        MsgBox "Invalid username/password combination.", vbOKOnly, "Login Result"
        txtUserName.SetFocus
    End If
     
    Set rs = Nothing
    
    'If LoginSucceeded Then Me.Visible = False
    If LoginSucceeded Then
        Unload Me
    End If
   
exit_sub:
    Exit Sub
   
err_handler:
    LoginErrorMsg = Err.Description
    LoginSucceeded = False
    Me.Visible = False
    Resume exit_sub
Resume
End Sub


Private Sub Form_Activate()
    txtUserName.Text = User
    txtPassword.Text = ""
    
    If Len(Trim$(User)) <> 0 Then
        txtPassword.SetFocus
    End If
End Sub


Private Sub Form_Load()
    ' ## Set the icon (doesn't use bitmap data until runtime making dll size smaller)
    'Me.Icon = frmWellSecurity.Icon
    
    lblWelcome.Caption = "Welcome, " + ActiveDirectoryLib.GetCurrentUser + "!"
    If IsWindowsUserAvailable Then
    
        'ARS-20120327   - change dbgrid backcolor
        tdgWindowsUser.DeadAreaBackColor = vbButtonFace
    
        PopulateWindowsUserList
        If mobjUsers.Count <= 3 Then
            tdgWindowsUser.Height = mobjUsers.Count * 600
        Else
            tdgWindowsUser.Height = 3 * 600
        End If
        fraWindowsUser.Height = tdgWindowsUser.Height + 500
        fraRWEBLogin.Top = fraWindowsUser.Top + tdgWindowsUser.Height + 500
        Height = lblWelcome.Height + fraWindowsUser.Height + fraRWEBLogin.Height + 600
    Else
        Height = fraRWEBLogin.Height + lblWelcome.Height + 600
        'lblWelcome.Visible = False
        fraWindowsUser.Visible = False
        fraRWEBLogin.Top = lblWelcome.Height + 100
    End If
    
'#If PE Then
    
    Dim lR As Long
    lR = SetTopMostWindow(Me.hwnd, True)
    
'#End If
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    ' If the Close button was pressed, hide the
    '   dialog box instead of unloading it.
    If UnloadMode = vbFormControlMenu Then
        LoginSucceeded = False
        LoginErrorMsg = "Login request cancelled by user"
        Cancel = True
        Me.Visible = False
    End If

End Sub

Private Sub tdgWindowsUser_Click()
    tdgWindowsUser.PostMsg MESSAGE_ID_CLICK
End Sub

Private Sub tdgWindowsUser_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal col As Integer, ByVal CellStyle As TrueDBGrid80.StyleDisp)
    
    If col = 0 Then
        CellStyle.BackgroundPicture = LoadResPicture(102, vbResBitmap)
        CellStyle.BackgroundPictureDrawMode = dbgBPCenter
    ElseIf col = 2 Then
        CellStyle.BackgroundPicture = LoadResPicture(104, vbResBitmap)
        CellStyle.BackgroundPictureDrawMode = dbgBPCenter
    End If
    
End Sub

Private Sub tdgWindowsUser_PostEvent(ByVal MsgId As Integer)
    
    On Error GoTo ErrorHandler
    
    If MsgId = MESSAGE_ID_CLICK Then
        If tdgWindowsUser.col = 2 Then
            LoginSucceeded = True
            Set mobjLoggedInUser = mobjUsers.Item(tdgWindowsUser.Bookmark + 1)
            Dim objSecurityManager As clsSecurityManager
            Set objSecurityManager = New clsSecurityManager
            If Not objSecurityManager.AreAllWellPermissionsCheckSumCorrect(mobjLoggedInUser) Then
                Err.Raise vbObjectError + 20000 + 600, "Login", "User login data is corrupted."
            End If
            SetLoginParameter mobjLoggedInUser
            Unload Me
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    If Err.Number <> vbObjectError + 20000 + 600 Then
        MsgBox Err.Description, vbCritical
    Else
        LoginErrorMsg = Err.Description
        LoginSucceeded = False
        Unload Me
    End If
    
End Sub

Private Sub SetLoginParameter(ByRef SelectedLogin As clsLogin)
    
    With SelectedLogin
        User = .User
        UserLevel = .SecurityLevel.SecurityLevel
        UserID = .UserID
    End With
    ChangePassword = (chkChangePW.Value = vbChecked)
    
End Sub
    
Private Sub txtPassword_GotFocus()
   txtPassword.SelStart = 0
   txtPassword.SelLength = Len(txtPassword)
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
End Sub


Private Sub txtUserName_GotFocus()
   txtUserName.SelStart = 0
   txtUserName.SelLength = Len(txtUserName)
End Sub

Private Sub txtUserName_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub PopulateWindowsUserList()
    
    If mobjUsers Is Nothing Then
        Exit Sub
    End If
    
    If mobjUsers.Count = 0 Then
        Exit Sub
    End If
    
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, mobjUsers.Count - 1, 0, 2
    
    Dim objUser As clsLogin, i As Long
    For Each objUser In mobjUsers
        objArray.Value(i, 1) = objUser.User + vbCrLf + objUser.SecurityLevel.LevelName
        objArray.Value(i, 2) = 1
        i = i + 1
    Next objUser
    
    tdgWindowsUser.Array = objArray
    tdgWindowsUser.ReBind
    
End Sub

Private Function IsWindowsUserAvailable() As Boolean
    
    IsWindowsUserAvailable = False
    
    If mobjUsers Is Nothing Then
        Exit Function
    End If
    
    If mobjUsers.Count = 0 Then
        Exit Function
    End If
    
    IsWindowsUserAvailable = True
    
End Function
