VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "Comdlg32.ocx"
Begin VB.Form frmEncoding 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB XML Encoding"
   ClientHeight    =   3375
   ClientLeft      =   2550
   ClientTop       =   3570
   ClientWidth     =   6030
   Icon            =   "frmEncoding.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3375
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   60
      Top             =   2505
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CheckBox chkDetails 
      Caption         =   "Show details"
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
      Left            =   270
      TabIndex        =   10
      Top             =   3075
      WhatsThisHelpID =   3019
      Width           =   2760
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   458
      TabIndex        =   6
      Top             =   2385
      WhatsThisHelpID =   3020
      Width           =   2355
   End
   Begin VB.CommandButton cmdSaveEncoding 
      Caption         =   "Try Importing Again"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   3218
      TabIndex        =   5
      Top             =   2385
      WhatsThisHelpID =   3021
      Width           =   2355
   End
   Begin VB.TextBox txtError 
      BackColor       =   &H80000018&
      Height          =   1530
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Text            =   "frmEncoding.frx":030A
      Top             =   3360
      Visible         =   0   'False
      Width           =   6045
   End
   Begin VB.PictureBox picControlContainer 
      BorderStyle     =   0  'None
      Height          =   2265
      Left            =   0
      ScaleHeight     =   2265
      ScaleWidth      =   6585
      TabIndex        =   0
      Top             =   0
      Width           =   6585
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "..."
         Height          =   270
         Left            =   5325
         TabIndex        =   9
         Top             =   1725
         WhatsThisHelpID =   3022
         Width           =   330
      End
      Begin VB.TextBox txtFilename 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1650
         TabIndex        =   8
         Text            =   "Text2"
         Top             =   1695
         WhatsThisHelpID =   3023
         Width           =   3615
      End
      Begin VB.ComboBox cboEncoding 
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
         Left            =   1650
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1050
         WhatsThisHelpID =   3013
         Width           =   3615
      End
      Begin VB.Label Label3 
         Caption         =   "XML Filename:"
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
         Left            =   375
         TabIndex        =   7
         Top             =   1725
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   $"frmEncoding.frx":0317
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   75
         TabIndex        =   4
         Top             =   90
         Width           =   5850
      End
      Begin VB.Line linInfoDestBot 
         BorderColor     =   &H80000014&
         X1              =   1028
         X2              =   4988
         Y1              =   810
         Y2              =   810
      End
      Begin VB.Line linInfoDestTop 
         BorderColor     =   &H80000010&
         X1              =   1028
         X2              =   4838
         Y1              =   795
         Y2              =   795
      End
      Begin VB.Label Label2 
         Caption         =   "Encoding:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   600
         TabIndex        =   1
         Top             =   1080
         Width           =   1485
      End
   End
End
Attribute VB_Name = "frmEncoding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit



'=========================================================================
'
'Name: frmEncoding
'Desc: This form is to give the user a chance to actually fix the problem
'of unexpected characters without any technical XML programming skill.
'It provides a combobox of encoding types based on W3C's list and a
'filename already populated by the filename of the failed load attempt.
'The specifics of the failed load attempt are placed in a text box and
'only displayed when the user requests details (checkbox).
'Original code: Rob Francis
'=========================================================================

'=========================================================================
'Form_Load
'=========================================================================
Private Sub Form_Load()
Dim objEncoding As New clsEncoding
    objEncoding.GetEncodingOptions cboEncoding
    Screen.MousePointer = vbDefault
End Sub


'=========================================================================
'SetErrorMsg
'Desc: Sets the text for the txtError TextBox.
'Created by: Rob Francis
'Creation date: 2 May 2006
'=========================================================================
Public Sub SetErrorMsg(ByVal strError As String)
    txtError.Text = "Full error details..." & vbCrLf & _
    "================================================" & _
    vbCrLf & vbCrLf & strError
End Sub


'=========================================================================
'SetFilename
'Desc: Sets the filename (and path) text for the txtFilename TextBox.
'Created by: Rob Francis
'Creation date: 3 May 2006
'=========================================================================
Public Sub SetFilename(ByVal strFileName As String)
    txtFilename.Text = strFileName
End Sub


'=========================================================================
'chkDetails_Click
'Desc: This will expand the window and display the details of the error
'causing the XML file to not load. By default it is off.
'Created by: Rob Francis
'Creation date: 3 May 2006
'=========================================================================
Private Sub chkDetails_Click()
    If chkDetails.Value = vbChecked Then
        txtError.Visible = True
        frmEncoding.Height = 5370
        chkDetails.Caption = "Hide details"
    Else
        txtError.Visible = False
        frmEncoding.Height = 3855
        chkDetails.Caption = "Show details"
    End If
    DoEvents
End Sub


'=========================================================================
'Cancel button
'Desc: This will simply close the window after setting the global flag to
'do nothing.
'Created by: Rob Francis
'Creation date: 2 May 2006
'=========================================================================
Private Sub cmdCancel_Click()
    modMain.blnRetryImport = False
    Unload Me
End Sub


'=========================================================================
'cmdSaveEncoding_Click
'Desc: This will actually modify the specified XML file's encoding type.
'After this it sets a global flag to indicate to the program to reattempt
'importing the file.
'Created by: Rob Francis
'Creation date: 3 May 2006
'=========================================================================
Private Sub cmdSaveEncoding_Click()
Dim objEncoding As New clsEncoding
Dim strXMLHeader As String
Dim strOldXML As String
Dim strXMLFile As String
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim intStartPos As Integer
    
    'Set the XML header
    strXMLHeader = "<?xml version=""1.0"""
    strXMLHeader = strXMLHeader & objEncoding.GetXMLEncodingType(cboEncoding)
    strXMLHeader = strXMLHeader & "?>"
    
    'Check that the XML file exists
    Set oFS = New Scripting.FileSystemObject
    strXMLFile = txtFilename.Text
    If oFS.FileExists(strXMLFile) = False Then
        modMain.blnRetryImport = False
        MsgBox "The file '" & strXMLFile & "' does not exist.", vbExclamation, "XML File Not Found"
        Exit Sub
    End If
    
    'Read in the old XML file
    Set oTS = oFS.OpenTextFile(strXMLFile, IOMode.ForReading)
    strOldXML = oTS.ReadAll
    oTS.Close
    
    'Remove the old XML header (if any)
    If Left(strOldXML, 13) = "<?xml version" Then
        intStartPos = InStr(1, strOldXML, vbCrLf)
        strOldXML = Mid(strOldXML, intStartPos)
    End If
    
    'Prepend the new XML header at the start
    strOldXML = strXMLHeader & strOldXML
    
    'Delete the old file
    oFS.DeleteFile strXMLFile, True
    
    
    'Write the new file
    Set oTS = oFS.CreateTextFile(strXMLFile, IOMode.ForWriting)
    oTS.Write strOldXML
    
    'Cleanup and close the window
    oTS.Close
    modMain.blnRetryImport = True
    modMain.strImportFileName = strXMLFile
    Unload Me
End Sub


'==========================================================================
'Browse
'Desc: Browse to an XML filename to use.
'Created by: Rob Francis
'Creation date: 3 May 2006
'==========================================================================
Private Sub cmdBrowse_Click()
Dim strFileName As String
    'Get the filename using a browsable dialog box
    strFileName = GetXMLFilenameWithDialog
    
    'Only update the filename if the user committed
    If Not strFileName = "" Then
        txtFilename = strFileName
    End If
End Sub

'==========================================================================
'GetXMLFilenameWithDialog
'Desc: Give the user feedback (hourglass) and prevent further selections being made
'simultaneously which may conflict by disabling objects.
'Created by: Rob Francis
'Creation date: 29 March 2006
'==========================================================================
Private Function GetXMLFilenameWithDialog() As String
Static blnNotFirstTime As Boolean
On Error GoTo Cancelled

    'Prepare the filename dialog and catch error if user cancels
    dlgFile.CancelError = True
    dlgFile.DefaultExt = "xml"
    dlgFile.DialogTitle = "Select XML Import File to Load"
    dlgFile.Filter = "XML Files (*.xml)|*.xml"
    
    'Set the initial directory. This should only be set the first time and
    'then use the last directory chosen by the user.
    If blnNotFirstTime Then
        dlgFile.InitDir = App.Path
        blnNotFirstTime = True
    End If
    
    'Display the filename dialog to the user
    dlgFile.ShowOpen
    
    'Return the result of the filename dialog
    GetXMLFilenameWithDialog = dlgFile.FileName
    Exit Function
    
Cancelled:
    'Dialog cancelled
    GetXMLFilenameWithDialog = ""
End Function
