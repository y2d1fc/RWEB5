VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmViewLog 
   Caption         =   "R-WEB Import Log Viewer"
   ClientHeight    =   7635
   ClientLeft      =   15
   ClientTop       =   3810
   ClientWidth     =   11520
   Icon            =   "frmViewLog.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7635
   ScaleWidth      =   11520
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdClipboard 
      Caption         =   "Copy to Clipboard"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   7425
      TabIndex        =   5
      Top             =   7110
      WhatsThisHelpID =   3034
      Width           =   1860
   End
   Begin RichTextLib.RichTextBox txtUpdate 
      Height          =   2745
      Left            =   90
      TabIndex        =   4
      Top             =   4020
      WhatsThisHelpID =   3035
      Width           =   4020
      _ExtentX        =   7091
      _ExtentY        =   4842
      _Version        =   393217
      BorderStyle     =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      TextRTF         =   $"frmViewLog.frx":08CA
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin RichTextLib.RichTextBox txtInsert 
      Height          =   2745
      Left            =   5115
      TabIndex        =   3
      Top             =   1005
      WhatsThisHelpID =   3036
      Width           =   4020
      _ExtentX        =   7091
      _ExtentY        =   4842
      _Version        =   393217
      BorderStyle     =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      TextRTF         =   $"frmViewLog.frx":094E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin RichTextLib.RichTextBox txtError 
      Height          =   2745
      Left            =   105
      TabIndex        =   2
      Top             =   1020
      WhatsThisHelpID =   3037
      Width           =   4020
      _ExtentX        =   7091
      _ExtentY        =   4842
      _Version        =   393217
      BorderStyle     =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      TextRTF         =   $"frmViewLog.frx":09D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   9480
      TabIndex        =   1
      Top             =   7095
      WhatsThisHelpID =   3038
      Width           =   1860
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   6585
      Left            =   -15
      TabIndex        =   0
      Top             =   360
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   11615
      MultiRow        =   -1  'True
      TabStyle        =   1
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Errors"
            Key             =   "ERROR"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Inserted"
            Key             =   "INSERT"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Updated"
            Key             =   "UPDATE"
            ImageVarType    =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "frmViewLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



'==========================================================================
'
'Name: frmViewLog
'Desc: This form provides the user with an interface for viewing the log
'files after an XML import has occurred. The logs are split into 3 categories
'namely ERROR, INSERT, and UPDATE. The user can easily switch between the
'logs via tabs located at the top of the form.
'
'Created by: Rob Francis
'Creation date: 20th April 2006
'
'* Switched Textbox controls with RichTextBox controls on advice from an MVP
'to handle the character limitation that appeared with large logs being cut
'off.
'* Switched the loading routine to handle ReadAll at once to speed up the
'time between user clicking on View Log button and this form appearing.
'* Modified right margin of the textboxes to be 150 twips back instead of 100.
'==========================================================================



'==========================================================================
'Close button
'Desc: Closes the View Log window.
'==========================================================================
Private Sub cmdClose_Click()
    Unload frmViewLog
End Sub


'==========================================================================
'Form_Load
'Desc: Initialize the controls when the form loads.
'==========================================================================
Private Sub Form_Load()
    'Set the controls
    Form_Resize
    
    'Load in the log files
    txtError.Text = LoadLogFile("ERROR")
    txtInsert.Text = LoadLogFile("INSERT")
    txtUpdate.TextRTF = LoadLogFile("UPDATE")
    
    'Make txtError the default
    SetVisible "ERROR"
End Sub


'==========================================================================
'Form_Resize
'Desc: When the form resizes, update the controls to fit the new size.
'==========================================================================
Private Sub Form_Resize()
Dim intTextTopGap As Integer

    'When not in minimized state...
    If Not frmViewLog.WindowState = 1 Then
        'Set minimum size
        If frmViewLog.Width < 8040 Then frmViewLog.Width = 8040
        If frmViewLog.Height < 5580 Then frmViewLog.Height = 5580
        
        'Set the TabStrip
        TabStrip1.Left = 0
        TabStrip1.Width = frmViewLog.Width - 50 '(allow for scrollbar)
        TabStrip1.Height = frmViewLog.Height - (cmdClose.Height * 5)
        
        'Set the position of the Close button
        cmdClose.Top = (frmViewLog.Height - 500) - (cmdClose.Height * 1.5)
        cmdClose.Left = frmViewLog.Width - (cmdClose.Width * 1.5)
        
        'Set the two clipboard buttons
        cmdClipboard.Top = cmdClose.Top
        cmdClipboard.Left = cmdClose.Left - (cmdClipboard.Width + 100)
        
        'Set the size and position of txtError
        intTextTopGap = 400
        txtError.Left = TabStrip1.Left
        txtError.Width = TabStrip1.Width - 50
        txtError.Top = TabStrip1.Top + intTextTopGap
        txtError.Height = TabStrip1.Height - intTextTopGap
        
        'Set txtInsert to the same size and position as txtError
        txtInsert.Left = txtError.Left
        txtInsert.Width = txtError.Width - 50
        txtInsert.Top = txtError.Top
        txtInsert.Height = txtError.Height
        
        'Set txtUpdate to the same size and position as txtError
        txtUpdate.Left = txtError.Left
        txtUpdate.Width = txtError.Width - 50
        txtUpdate.Top = txtError.Top
        txtUpdate.Height = txtError.Height
    End If
End Sub

'==========================================================================
'TabStrip1_Click
'Desc: This event fires whenever the TabStrip is clicked and will set the
'visible tab.
'==========================================================================
Private Sub TabStrip1_Click()
    SetVisible TabStrip1.SelectedItem.Key
End Sub


'==========================================================================
'SetVisible
'Desc: Sets the visible tab based on the parameter passed.
'==========================================================================
Private Sub SetVisible(ByVal strTabKey As String)
    Select Case strTabKey
    Case "ERROR"
        txtError.Visible = True
        txtInsert.Visible = False
        txtUpdate.Visible = False
    Case "INSERT"
        txtError.Visible = False
        txtInsert.Visible = True
        txtUpdate.Visible = False
    Case "UPDATE"
        txtError.Visible = False
        txtInsert.Visible = False
        txtUpdate.Visible = True
    End Select
End Sub


'==========================================================================
'LoadLogFile
'Desc: Reads in the log file if it exists.
'==========================================================================
Public Function LoadLogFile(ByVal strLogType As String) As String
Dim objFS As New FileSystemObject
Dim objTS As TextStream
Dim strPath As String
Dim strLogResult As String

    strPath = modLogFile.GetLogFileName(strLogType)
    
    'Check if the file exists
    If objFS.FileExists(strPath) Then
        'Open the text file
        Set objTS = objFS.OpenTextFile(strPath)
        
        'Read in the contents
        On Error Resume Next
        If Not objTS.AtEndOfStream Then
            strLogResult = objTS.ReadAll
        End If
        
        'Cleanup
        objTS.Close
    End If
    
    'Return the contents of the log file
    LoadLogFile = strLogResult
    
    'Cleanup
    ReleaseObject objFS
End Function


'==========================================================================
'cmdClipboard_Click
'Desc: Copies the contents of the currently selected log into the clipboard.
'==========================================================================
Private Sub cmdClipboard_Click()
    'Clear the clipboard contents
    Clipboard.Clear
    
    'Set the clipboard contents
    Select Case TabStrip1.SelectedItem.Key
        Case "ERROR": Clipboard.SetText txtError.Text
        Case "INSERT": Clipboard.SetText txtInsert.Text
        Case "UPDATE": Clipboard.SetText txtUpdate.Text
    End Select
End Sub


