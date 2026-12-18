VERSION 5.00
Begin VB.Form frmRestore 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Restore Progress"
   ClientHeight    =   3195
   ClientLeft      =   810
   ClientTop       =   765
   ClientWidth     =   5970
   Icon            =   "frmRestore.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   5970
   ShowInTaskbar   =   0   'False
   Begin VB.Label Label1 
      Caption         =   "SQL Server is currently in the process of restoring the backup set."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   900
      TabIndex        =   0
      Top             =   300
      Width           =   3915
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   165
      Picture         =   "frmRestore.frx":000C
      Top             =   150
      Width           =   480
   End
End
Attribute VB_Name = "frmRestore"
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
    lHeight = 20
    lTop = 88
    MoveWindow m_hProgBar, lLeft, lTop, lWidth, lHeight, True

End Sub


Private Sub Form_Unload(Cancel As Integer)
    DestroyWindow m_hProgBar
End Sub


