VERSION 5.00
Begin VB.Form frmSubscription 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "New Subscription"
   ClientHeight    =   5460
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6165
   Icon            =   "frmSubscription.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   6165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Publication"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   120
      TabIndex        =   7
      Top             =   2160
      Width           =   5955
      Begin VB.CommandButton cmdPublication 
         Caption         =   "Publication..."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4350
         TabIndex        =   12
         Top             =   540
         Width           =   1455
      End
      Begin VB.TextBox txtPublisher 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1350
         TabIndex        =   11
         Top             =   180
         Width           =   1665
      End
      Begin VB.TextBox txtPublication 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1350
         TabIndex        =   10
         Top             =   1350
         Width           =   1665
      End
      Begin VB.TextBox txtLogin 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1350
         TabIndex        =   9
         Top             =   570
         Width           =   1665
      End
      Begin VB.TextBox txtPassword 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1350
         PasswordChar    =   "*"
         TabIndex        =   8
         Top             =   960
         Width           =   1665
      End
      Begin VB.Label Label2 
         Caption         =   "Publisher"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   90
         TabIndex        =   16
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Login"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   15
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label Label4 
         Caption         =   "Password"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   14
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Publication"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   13
         Top             =   1410
         Width           =   1215
      End
   End
   Begin VB.ComboBox cboSubType 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   1470
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   4230
      Width           =   2055
   End
   Begin VB.CommandButton cmdNewDatabase 
      Caption         =   "New Database..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4440
      TabIndex        =   3
      Top             =   1650
      Width           =   1455
   End
   Begin VB.ListBox lstDatabase 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1620
      Left            =   120
      TabIndex        =   2
      Top             =   390
      Width           =   4185
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   4830
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Top             =   4830
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Subscription Type"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   405
      Left            =   120
      TabIndex        =   5
      Top             =   4200
      Width           =   1365
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Select the database in which to create the subscription:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   150
      Width           =   4005
   End
End
Attribute VB_Name = "frmSubscription"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public bOK As Boolean

Public sSubscriberDB As String

Public sPublisher As String
Public sPublisherLogin As String
Public sPublisherPassword As String

Public sPublication As String
Public sPublicationDB As String

Public sDistributor As String
Public sDistributorLogin As String
Public sDistributorPassword As String

Public lPriority As Long


Private Sub cmdCancel_Click()
    bOK = False
    Unload Me
End Sub


Private Sub cmdNewDatabase_Click()
    frmNewDB.Show vbModal, Me
    
    ShowDatabases
End Sub

Private Sub cmdOK_Click()
    
    If lstDatabase.ListIndex >= 0 Then
        sSubscriberDB = lstDatabase.Text
    Else
        MsgBox "You must choose a destination database for the subscription.", vbExclamation
        Exit Sub
    End If
    
    sPublisher = txtPublisher.Text
    If Trim$(sPublisher) = "" Then
        MsgBox "You must supply a Publisher.", vbExclamation
        Exit Sub
    End If
    
    sPublisherLogin = txtLogin.Text
    If Trim$(sPublisher) = "" Then
        MsgBox "You must supply a Login Name.", vbExclamation
        Exit Sub
    End If
    sPublisherPassword = txtPassword.Text
    
    sPublication = txtPublication.Text
    If Trim$(sPublication) = "" Then
        MsgBox "You must supply a Publication.", vbExclamation
        Exit Sub
    End If
    'sPublicationDB = .sPublicationDB
    
    sDistributor = sPublisher
    
    sDistributorLogin = sPublisherLogin
    sDistributorPassword = sPublisherPassword
    
    If cboSubType.ListIndex = 1 Then
        lPriority = 90  'Rig
    Else
        lPriority = 30  'Office
    End If
    
    bOK = True
    Unload Me

End Sub


Private Sub cmdPublication_Click()
Dim frmPubConnect As frmPublisher
    
    Set frmPubConnect = New frmPublisher
    With frmPubConnect
        .sPubLogin = "RWEB_Login"
        .sPubPass = DEFAULT_USER_PWD   '"power"
        
        .Show vbModal, Me
        
        If .bPassBack = False Then
            GoTo exit_sub
        End If
    

        sPublisher = .sPublisher
        sPublisherLogin = .sPubLogin
        sPublisherPassword = .sPubPass
        
        sPublication = .sPublication
        sPublicationDB = .sPublicationDB
        
        sDistributor = .sDistributor
        sDistributorLogin = .sDistLogin
        sDistributorPassword = .sDistPass
        
        txtPublisher.Text = sPublisher
        txtLogin.Text = sPublisherLogin
        txtPassword.Text = sPublisherPassword
        txtPublication.Text = sPublication
    End With
    
exit_sub:
    ReleaseObject frmPubConnect
    Exit Sub

End Sub


Private Sub Form_Load()
    bOK = False

    txtLogin.Locked = True
    txtLogin.BackColor = vbButtonFace
    txtPassword.Locked = True
    txtPassword.BackColor = vbButtonFace
    txtPublication.Locked = True
    txtPublication.BackColor = vbButtonFace
    txtPublisher.Locked = True
    txtPublisher.BackColor = vbButtonFace
End Sub


Public Sub Initialise()
    
    bOK = False
    
    ShowDatabases
    
    cboSubType.Clear
    cboSubType.AddItem "Office"
    cboSubType.AddItem "Rig"
    cboSubType.ListIndex = 1
End Sub


Private Sub ShowDatabases()
Dim oDatabase As SQLDMO.Database

    On Error GoTo err_handler
    
    lstDatabase.Clear
    
    For Each oDatabase In objServer.Databases
        If oDatabase.SystemObject = False And UCase(oDatabase.Name) <> "PUBS" And UCase(oDatabase.Name) <> "NORTHWIND" Then
            lstDatabase.AddItem oDatabase.Name
        End If
    Next
    
exit_sub:
    ReleaseObject oDatabase
    Exit Sub
    
err_handler:
    Resume exit_sub
End Sub


Private Sub txtLogin_DblClick()
    txtLogin.Locked = False
    txtLogin.BackColor = vbWindowBackground
End Sub


Private Sub txtPassword_DblClick()
    txtPassword.Locked = False
    txtPassword.BackColor = vbWindowBackground
End Sub


Private Sub txtPublication_DblClick()
    txtPublication.Locked = False
    txtPublication.BackColor = vbWindowBackground
End Sub

Private Sub txtPublisher_DblClick()
    txtPublisher.Locked = False
    txtPublisher.BackColor = vbWindowBackground
End Sub
