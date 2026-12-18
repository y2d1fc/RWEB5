VERSION 5.00
Begin VB.Form frmLASFilesDialog 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LAS Files"
   ClientHeight    =   4635
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8640
   Icon            =   "frmLASFilesDialog.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   8640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   " LAS File (optional):"
      Height          =   3825
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8595
      Begin VB.CommandButton Command1 
         Caption         =   "-"
         Height          =   315
         Left            =   8040
         TabIndex        =   7
         Top             =   1770
         Width           =   345
      End
      Begin VB.CommandButton cmdAddLas 
         Caption         =   "+"
         Height          =   315
         Left            =   8010
         TabIndex        =   6
         Top             =   390
         Width           =   345
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Left            =   150
         TabIndex        =   5
         Top             =   780
         Width           =   7815
      End
      Begin VB.TextBox txtLasFilePath 
         Height          =   315
         Left            =   150
         TabIndex        =   4
         Top             =   390
         Width           =   7455
      End
      Begin VB.CommandButton cmdBrowseLas 
         Caption         =   "..."
         Height          =   315
         Left            =   7650
         TabIndex        =   3
         Top             =   390
         Width           =   315
      End
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2610
      TabIndex        =   1
      Top             =   4140
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   4140
      Width           =   1215
   End
End
Attribute VB_Name = "frmLASFilesDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAddLas_Click()
    
    'Validate
    If Trim$(txtLasFilePath.Text) = "" Then
        MsgBox "Please enter LAS file path.", vbExclamation
        txtLasFilePath.SetFocus
        Exit Sub
    End If
    
    Dim strLASFile As String
    strLASFile = Trim$(txtLasFilePath.Text)
    
    If Dir(strLASFile) = "" Then
        MsgBox "LAS file could not be found.", vbExclamation
        txtLasFilePath.SetFocus
        Exit Sub
    End If
    
    If IsFileInTheCollection(Config.LasFiles, strLASFile) Then
        MsgBox "LAS file has been selected.", vbExclamation
        txtLasFilePath.SetFocus
        Exit Sub
    End If
    
    Config.LasFiles.Add strLASFile
    
    
    
End Sub


Private Function IsFileInTheCollection(ByVal Col As Collection, ByVal FileToCheck As String) As Boolean
    
    Dim strFileToCheck As String
    strFileToCheck = UCase$(Trim$(FileToCheck))
    
    Dim strFile As Variant
    For Each strFile In Col
        If UCase$(Trim$(strFile)) = strFileToCheck Then
            IsFileInTheCollection = True
            Exit Function
        End If
    Next strFile
    
    IsFileInTheCollection = False
    
End Function
