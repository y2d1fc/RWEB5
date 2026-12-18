VERSION 5.00
Begin VB.Form frmCrypKeyRetry 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dialog Caption"
   ClientHeight    =   2010
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4905
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmCrypKeyRetry.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSetup 
      Caption         =   "Authorization Options"
      Height          =   615
      Left            =   1860
      TabIndex        =   2
      Top             =   1230
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   615
      Left            =   3570
      TabIndex        =   1
      Top             =   1230
      Width           =   1215
   End
   Begin VB.CommandButton cmdRetry 
      Caption         =   "Retry"
      Default         =   -1  'True
      Height          =   615
      Left            =   90
      TabIndex        =   0
      Top             =   1230
      Width           =   1215
   End
   Begin VB.Label lblMessage 
      BorderStyle     =   1  'Fixed Single
      Height          =   915
      Left            =   90
      TabIndex        =   3
      Top             =   150
      Width           =   4695
   End
End
Attribute VB_Name = "frmCrypKeyRetry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bRetryAuthorize As Boolean
Public bCancel As Boolean
Public bRetry As Boolean
Public bAuthorizeSuccess As Boolean

Dim bLoaded As Boolean


Private Sub cmdCancel_Click()
   bRetryAuthorize = False
   bRetry = False
   bCancel = True
   bAuthorizeSuccess = False
   
   Unload Me
   'Me.Hide
End Sub

Private Sub cmdRetry_Click()
Dim nAuthResult As CKAuthErrorEnum
Dim sMsg As String
Dim nEntries As Long
Dim lVar As Long
Dim oSnapRecord As CrypKeyCOM7Lib.CrypKeySDK7FloatRecord
Dim szStartTimeBuf As String
Dim szUpdateTimeBuf As String

   Screen.MousePointer = vbHourglass
   'nAuthResult = CKey.GetAuthorization2(0)    'Use 0 as decrement
   
    'initialized against targeted license
    If Not blnIsServerLicenseManager Then
        objManager.Init lmtClient, strLicenseFolder
    Else
        objManager.Init lmtLicenseServer, strLicenseFolder
    End If
   
   nAuthResult = objManager.CrypkeyObject.GetAuthorization2(0)
   Screen.MousePointer = vbDefault

   If nAuthResult <> CKAuthOk Then
      If nAuthResult > 0 Then
         'sMsg = CKey.ExplainErr(CKAuthError, nAuthResult)  'CKAuthError=1
         sMsg = objManager.LastErrorMessage
         
         lblMessage.Caption = sMsg
         'If MsgBox("Authorization Failure" & vbCrLf & vbCrLf & sMsg & vbCrLf & vbCrLf & "Do you want to retry?", vbQuestion + vbYesNoCancel, "R-WEB Authorization") = vbYes Then
         '   GoTo RetryAuthorization
         'End If
         lVar = objManager.FloatingLicenseTakeSnapshot(nEntries)

         Set oSnapRecord = New CrypKeyCOM7Lib.CrypKeySDK7FloatRecord
         lVar = objManager.FloatingLicenseGetRecord(0, oSnapRecord)
         szStartTimeBuf = String$(30, Chr$(0))
         szUpdateTimeBuf = String$(30, Chr$(0))
         lVar = objManager.CKTimeString(szStartTimeBuf, oSnapRecord.nStartTime)
         lVar = objManager.CKTimeString(szUpdateTimeBuf, oSnapRecord.nUpdate)

         'Debug.Print nEntries & " " & oSnapRecord.strComputerName & " " & oSnapRecord.strUserName & " " & szStartTimeBuf & " " & szUpdateTimeBuf
         ReleaseObject oSnapRecord
      End If
   Else
      bRetry = True
      bRetryAuthorize = False
      bAuthorizeSuccess = (nAuthResult = CKAuthOk)
      bCancel = False
      Unload Me
   End If
End Sub


Private Sub cmdSetup_Click()
   bRetryAuthorize = True
   bRetry = False
   bCancel = False
   bAuthorizeSuccess = False
   
   Me.Hide
End Sub


Private Sub Form_Activate()
   If Not bLoaded Then
      bLoaded = True
      'cmdRetry_Click
      
    cmdSetup.Enabled = Not frmCrypKeyAuthorize.Visible
    
   End If
End Sub

Private Sub Form_Load()

    FontFormControls Me

    bLoaded = False
    blnShowRetryForm = False
    
    Me.Caption = "Authorization Failure"

    lblMessage.Caption = objManager.LastErrorMessage

    bRetryAuthorize = False
    bCancel = True
    bRetry = False

    Dim lR As Long
    lR = SetTopMostWindow(Me.hwnd, True)
End Sub


Private Sub Form_Unload(Cancel As Integer)
    '
End Sub

