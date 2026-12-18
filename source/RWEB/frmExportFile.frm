VERSION 5.00
Begin VB.Form frmExportFile 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7935
   Icon            =   "frmExportFile.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   7935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   525
      Left            =   3330
      TabIndex        =   3
      Top             =   5250
      Width           =   1245
   End
   Begin VB.FileListBox File1 
      Height          =   2040
      Left            =   3780
      Pattern         =   "*.txt;*.csv"
      TabIndex        =   2
      Top             =   1710
      Width           =   3975
   End
   Begin VB.DirListBox Dir1 
      Height          =   2565
      Left            =   1170
      TabIndex        =   1
      Top             =   1710
      Width           =   2565
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   1170
      TabIndex        =   0
      Top             =   1380
      Width           =   2595
   End
End
Attribute VB_Name = "frmExportFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

       Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias _
         "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

       Private Type OPENFILENAME
         lStructSize As Long
         hwndOwner As Long
         hInstance As Long
         lpstrFilter As String
         lpstrCustomFilter As String
         nMaxCustFilter As Long
         nFilterIndex As Long
         lpstrFile As String
         nMaxFile As Long
         lpstrFileTitle As String
         nMaxFileTitle As Long
         lpstrInitialDir As String
         lpstrTitle As String
         flags As Long
         nFileOffset As Integer
         nFileExtension As Integer
         lpstrDefExt As String
         lCustData As Long
         lpfnHook As Long
         lpTemplateName As String
       End Type

       Private Sub Command1_Click()
Dim OpenFile As OPENFILENAME
Dim lReturn As Long
Dim sFilter As String

   OpenFile.lStructSize = Len(OpenFile)
   OpenFile.hwndOwner = Me.hwnd
   OpenFile.hInstance = App.hInstance
   sFilter = "Text Files (*.txt,*.csv)" & Chr(0) & "*.txt;*.csv" & Chr(0)
   OpenFile.lpstrFilter = sFilter
   OpenFile.nFilterIndex = 1
   OpenFile.lpstrFile = String(257, 0)
   OpenFile.nMaxFile = Len(OpenFile.lpstrFile) - 1
   OpenFile.lpstrFileTitle = OpenFile.lpstrFile
   OpenFile.nMaxFileTitle = OpenFile.nMaxFile
   'OpenFile.lpstrInitialDir = "C:\"
   OpenFile.lpstrTitle = "Use the Comdlg API not the OCX"
   OpenFile.flags = 0
   lReturn = GetOpenFileName(OpenFile)
   
   If lReturn = 0 Then
      MsgBox "The User pressed the Cancel Button"
   Else
      MsgBox "The user Chose " & Trim(OpenFile.lpstrFile)
   End If
End Sub


