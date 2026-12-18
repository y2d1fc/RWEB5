VERSION 5.00
Begin VB.Form frmLauncher 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB XML Import / Export"
   ClientHeight    =   5205
   ClientLeft      =   2295
   ClientTop       =   3435
   ClientWidth     =   8790
   Icon            =   "frmLauncher.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5205
   ScaleWidth      =   8790
   StartUpPosition =   1  'CenterOwner
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton btnExport 
      Caption         =   "&Export"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7260
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLauncher.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   615
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3032
      Width           =   1395
   End
   Begin VB.PictureBox picWizard 
      BackColor       =   &H00EAC4A6&
      Height          =   5175
      Index           =   0
      Left            =   0
      Picture         =   "frmLauncher.frx":057C
      ScaleHeight     =   5115
      ScaleWidth      =   3540
      TabIndex        =   2
      Top             =   0
      Width           =   3600
      Begin VB.CommandButton cmdBeta 
         Caption         =   "Beta Software - Disclaimer"
         Height          =   330
         Left            =   585
         TabIndex        =   17
         Top             =   4695
         Visible         =   0   'False
         WhatsThisHelpID =   3033
         Width           =   2430
      End
      Begin VB.PictureBox Picture1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   1080
         Left            =   300
         Picture         =   "frmLauncher.frx":0BEB
         ScaleHeight     =   1080
         ScaleWidth      =   1260
         TabIndex        =   16
         Top             =   300
         Width           =   1260
      End
      Begin VB.Label lblTip 
         BackStyle       =   0  'Transparent
         Caption         =   "DO NOT use this utility if the Source and Destination databases are part of the same replication system."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   750
         Index           =   2
         Left            =   360
         TabIndex        =   15
         Top             =   4050
         Width           =   3135
      End
      Begin VB.Image imgBullet 
         Height          =   60
         Index           =   0
         Left            =   180
         Picture         =   "frmLauncher.frx":0EF9
         Top             =   4110
         Width           =   60
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "and"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   1560
         TabIndex        =   12
         Top             =   765
         Width           =   1605
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Export"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   495
         Left            =   1680
         TabIndex        =   11
         Top             =   990
         Width           =   1605
      End
      Begin VB.Label Label41 
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Select an Option for either Importing Well Data or Exporting Well Data."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   645
         Left            =   120
         TabIndex        =   7
         Top             =   1560
         Width           =   3375
      End
      Begin VB.Label lblTipHeader 
         BackStyle       =   0  'Transparent
         Caption         =   "Tips"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Index           =   0
         Left            =   150
         TabIndex        =   6
         Top             =   2280
         Width           =   1575
      End
      Begin VB.Label lblTip 
         BackStyle       =   0  'Transparent
         Caption         =   "Select the Export Button to Export an entire well to an XML file format.  "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   675
         Index           =   0
         Left            =   360
         TabIndex        =   5
         Top             =   2670
         Width           =   3105
      End
      Begin VB.Label Label38 
         BackStyle       =   0  'Transparent
         Caption         =   "Import"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   495
         Left            =   1680
         TabIndex        =   4
         Top             =   165
         Width           =   1605
      End
      Begin VB.Label lblTip 
         BackStyle       =   0  'Transparent
         Caption         =   "Select the Import Button to Import Well Data from an R-WEB Generated XML File."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   465
         Index           =   1
         Left            =   360
         TabIndex        =   3
         Top             =   3390
         Width           =   3135
      End
      Begin VB.Image imgBullet 
         Height          =   60
         Index           =   7
         Left            =   180
         Picture         =   "frmLauncher.frx":0F6B
         Top             =   2730
         Width           =   60
      End
      Begin VB.Image imgBullet 
         Height          =   60
         Index           =   8
         Left            =   180
         Picture         =   "frmLauncher.frx":0FDD
         Top             =   3450
         Width           =   60
      End
   End
   Begin VB.CommandButton btnImport 
      Caption         =   "&Import"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7260
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLauncher.frx":104F
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2055
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3030
      Width           =   1395
   End
   Begin VB.CommandButton btnExit 
      Cancel          =   -1  'True
      Caption         =   "E&xit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7260
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmLauncher.frx":12C1
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3615
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3031
      Width           =   1395
   End
   Begin VB.Line Line6 
      BorderColor     =   &H80000009&
      X1              =   3840
      X2              =   8640
      Y1              =   3510
      Y2              =   3510
   End
   Begin VB.Line Line5 
      BorderColor     =   &H80000009&
      X1              =   3840
      X2              =   8640
      Y1              =   1950
      Y2              =   1950
   End
   Begin VB.Line Line4 
      BorderColor     =   &H80000009&
      X1              =   3840
      X2              =   8640
      Y1              =   510
      Y2              =   510
   End
   Begin VB.Label lblVersion 
      Alignment       =   2  'Center
      Caption         =   "Version"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000002&
      Height          =   255
      Left            =   3600
      TabIndex        =   14
      Top             =   4920
      Width           =   5055
   End
   Begin VB.Label Label3 
      Caption         =   "Exit this application"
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
      Left            =   3840
      TabIndex        =   10
      Top             =   3615
      Width           =   3255
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000010&
      X1              =   3840
      X2              =   8640
      Y1              =   3495
      Y2              =   3495
   End
   Begin VB.Label Label2 
      Caption         =   "Import R-WEB Well Data From an XML File"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3840
      TabIndex        =   9
      Top             =   2055
      Width           =   3615
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000010&
      X1              =   3840
      X2              =   8640
      Y1              =   1935
      Y2              =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Export R-WEB Well Data to an XML File"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3840
      TabIndex        =   8
      Top             =   615
      Width           =   3615
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   3840
      X2              =   8640
      Y1              =   495
      Y2              =   495
   End
   Begin VB.Menu mnuSetup 
      Caption         =   "Setup"
      Begin VB.Menu mnuSetupConnection 
         Caption         =   "Set Database Connection"
      End
   End
End
Attribute VB_Name = "frmLauncher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==========================================================================
' ## frmLauncher
' ## Desc: Although this is the first form that the user sees when running this
' ## application, frmLauncher is not the startup object. It is called explicitly
' ## within modMain after other initial setup and initialization has been done.
' ##
' ## frmLauncher provides the user with the main options of importing, exporting
' ## or exiting the program.
' ##
' ## Original code: Mike McPheat
' ## Modified by: Rob Francis
' ## Modification date: 28th March 2006
' ## Modification description: Added comments to all code and tidied up some of
' ## the functionality for clarity.
'==========================================================================
Option Explicit


'==========================================================================
' ## Exit button
' ## Desc: Ends the program.
'==========================================================================
Private Sub btnExit_Click()
   End
End Sub


'==========================================================================
' ## Export button
' ## Desc: Displays the export form in a modal style and when the user has finished
' ## working it releases the memory used on that form.
'==========================================================================
Private Sub btnExport_Click()
    
    Dim frm As frmExport
    Set frm = New frmExport
    frm.Show vbModal, Me
    Set frm = Nothing
    
End Sub


'==========================================================================
' ## Import button
' ## Desc: Checks if the user is allowed to import XML data. If the can it
' ## displays the import form in a modal style and frees up the memory when the
' ## user has finished. If they are not allowed it displays a message.
'==========================================================================
Private Sub btnImport_Click()
'    If modMain.SecLevel_ImportUser <> modMain.Ops_User Then
'        'User does NOT have privilege to import XML
'        MsgBox "Only Operations user account can use this feature", vbExclamation, "R-WEB XML Import"
'    Else
        'User does have privilege to import XML
        frmImport.Show vbModal, Me
        Set frmImport = Nothing
'    End If
End Sub


'==========================================================================
' ## Beta button
' ## Desc: Display the beta information and disclaimer.
'==========================================================================
Private Sub cmdBeta_Click()
    frmBeta.Show vbModal, Me
End Sub

'==========================================================================
' ## Form_Load
' ## Desc: When the form is first loaded, set the label to show the version info.
'==========================================================================
Private Sub Form_Load()
    lblVersion.Caption = "R-WEB XML Utility Application Version - " _
    & Trim$(Str(App.Major)) + "." + Trim$(Str(App.Minor)) + "." + Trim$(Str(App.Revision)) '& " Beta 2"
End Sub

Private Sub mnuSetupConnection_Click()
On Error GoTo err_handler
    
    'ARS-20130414   trying new form
    'frmSetupOptions.Show vbModal ', Me
    frmSetupOptionsNew.Show vbModal
  
'    ShowDBServer
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".mnuSetupConnection_Click", 1
    Resume exit_sub
End Sub
