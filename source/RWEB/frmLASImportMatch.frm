VERSION 5.00
Begin VB.Form frmLASImportMatch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Match Depth"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3285
   HelpContextID   =   7
   Icon            =   "frmLASImportMatch.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   3285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAccept 
      Caption         =   "Accept"
      Enabled         =   0   'False
      Height          =   345
      Left            =   420
      TabIndex        =   2
      Top             =   2280
      Width           =   1125
   End
   Begin VB.ListBox lstDepth 
      Height          =   960
      Left            =   510
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   1050
      Width           =   2205
   End
   Begin VB.CommandButton cmdIgnore 
      Caption         =   "Ignore"
      Height          =   345
      Left            =   1680
      TabIndex        =   0
      Top             =   2280
      Width           =   1125
   End
   Begin VB.Label lblInfo 
      Caption         =   "The depth 30000.000 was not found in the LAS import file.  Select a corresponding depth to match against."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   3
      Top             =   180
      Width           =   3105
   End
End
Attribute VB_Name = "frmLASImportMatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 7
Option Explicit

Public sngDepth As Single
Public sngDepthAbove As Single
Public sngDepthBelow As Single
Public bDepthAbove As Boolean

Public sTempLASFile As String
Public bOK As Boolean


Private Sub cmdAccept_Click()
Dim lVar As Long

   bOK = True
   For lVar = 0 To lstDepth.ListCount - 1
      If lstDepth.Selected(lVar) Then
         bDepthAbove = (lstDepth.ItemData(lVar) = 1)
         Exit For
      End If
   Next
   Unload Me
End Sub


Private Sub cmdIgnore_Click()
   bOK = False
   Unload Me
End Sub


Private Sub Form_Load()

   FontFormControls Me
   
   Beep
   lblInfo.Caption = "The depth " & Format(sngDepth, "0.000") & " was not found in the LAS import file.  " _
      & "Select a corresponding depth to match against."
      
   bOK = False
   
   If sngDepthAbove <> CSng(-999) Then
      lstDepth.AddItem Format(sngDepthAbove, "0.000")
      lstDepth.ItemData(lstDepth.NewIndex) = 1
   End If
   If sngDepthBelow <> CSng(-999) Then
      lstDepth.AddItem Format(sngDepthBelow, "0.000")
      lstDepth.ItemData(lstDepth.NewIndex) = 0
   End If
   
   'Screen.MousePointer = vbArrow
End Sub


Private Sub lstDepth_ItemCheck(Item As Integer)
Dim lVar As Long
Dim bSelected As Boolean

   bSelected = False
   For lVar = 0 To lstDepth.ListCount - 1
      If lstDepth.Selected(lVar) Then
         bSelected = True
         Exit For
      End If
   Next

   cmdAccept.Enabled = bSelected
End Sub
