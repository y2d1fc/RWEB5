VERSION 5.00
Begin VB.Form frmProgress 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Backup Progress"
   ClientHeight    =   3195
   ClientLeft      =   3435
   ClientTop       =   3960
   ClientWidth     =   4680
   Icon            =   "frmProgress.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   Begin VB.Label lblDevice 
      Caption         =   "[Device]"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   240
      TabIndex        =   2
      Top             =   780
      Width           =   3615
   End
   Begin VB.Label lblDatabase 
      Caption         =   "Backing up database: XXXX to device(s):"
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
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   4275
   End
   Begin VB.Label lblProgress 
      Caption         =   "Backup in Progress..."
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
      Left            =   240
      TabIndex        =   0
      Top             =   210
      Width           =   2145
   End
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sCaption As String

Private m_hProgBar As Long


Public Sub ProgressVal(ByVal nProgress As Long)
      SendMessage m_hProgBar, PBM_SETPOS, nProgress, 0
End Sub



Private Sub Form_Load()

Dim lStyle As Long
Dim lLeft As Long
Dim lTop As Long
Dim lWidth As Long
Dim lHeight As Long

    lStyle = WS_CHILD Or WS_VISIBLE ' or PBS_SMOOTH or PBS_VERTICAL
    m_hProgBar = CreateWindowEx(0, PROGRESS_CLASS, vbNullString, _
            lStyle, 0, 0, 0, 0, hWnd, 0, App.hInstance, ByVal 0)

    lLeft = 18
    lWidth = 240 '(Me.ScaleWidth - Screen.TwipsPerPixelX * 16) / Screen.TwipsPerPixelX
    lWidth = (Me.ScaleWidth / Screen.TwipsPerPixelX) - (18 * 2)
    lHeight = 20
    lTop = 88
    MoveWindow m_hProgBar, lLeft, lTop, lWidth, lHeight, True

End Sub


Private Sub Form_Unload(Cancel As Integer)
    DestroyWindow m_hProgBar
End Sub
