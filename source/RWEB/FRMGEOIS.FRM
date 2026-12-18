VERSION 4.00
Begin VB.Form frmGeoIS 
   Caption         =   "GeoIS Geological Information System"
   ClientHeight    =   9150
   ClientLeft      =   1035
   ClientTop       =   1665
   ClientWidth     =   10545
   Height          =   9840
   Left            =   975
   LinkTopic       =   "Form1"
   ScaleHeight     =   9150
   ScaleWidth      =   10545
   Top             =   1035
   Width           =   10665
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileNew 
         Caption         =   "&New Well"
      End
      Begin VB.Menu mnuFileOpen 
         Caption         =   "&Open Well"
      End
      Begin VB.Menu mnudummy1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileSetup 
         Caption         =   "&Setup"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnudummy2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditWell 
         Caption         =   "&Well"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnudummy3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditDesc 
         Caption         =   "&Descriptions"
         Begin VB.Menu mnuEditDescCuttings 
            Caption         =   "&Cuttings"
            Enabled         =   0   'False
         End
         Begin VB.Menu mnuEditDescSidewall 
            Caption         =   "&Sidewall Core"
            Enabled         =   0   'False
         End
         Begin VB.Menu mnuEditDescCoreChip 
            Caption         =   "C&ore Chip"
            Enabled         =   0   'False
         End
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "&Report"
      Begin VB.Menu mnuReportDaily 
         Caption         =   "&Daily"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuReportSidewall 
         Caption         =   "&Sidewall"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuReportCuttings 
         Caption         =   "&Cuttings"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuReportCoreChip 
         Caption         =   "C&ore Chip"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpContents 
         Caption         =   "&Contents"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnudummy4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmGeoIS"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
Private Sub WellSelected(bSelect As Boolean)

    ' A well is/is not selected
    If bSelect Then
        bWellOpen = True
        mnuEditWell.Enabled = True
        mnuEditDescCuttings = True
    Else
        bWellOpen = False
        mnuEditWell.Enabled = False
        mnuEditDescCuttings = False
    End If
    
End Sub
Private Sub Form_Load()

    Left = 0
    Top = 0
    If DEBUGGING Then
        Width = 0.8 * Screen.Width
        Height = 0.8 * Screen.Height
    Else
        Width = Screen.Width
        Height = Screen.Height
    End If
    
End Sub
Private Sub mnuEditDescCuttings_Click()
    
    Load frmCuttingsHeader
    Call frmCuttingsHeader.Initialise
    frmCuttingsHeader.Show

End Sub

Private Sub mnuEditWell_Click()
    
    Load frmWellEdit
    
    frmWellEdit.Caption = "Edit Well"
    frmWellEdit.btnCancel.Visible = False

    Call frmWellEdit.Initialise
    frmWellEdit.Show
    
End Sub


Private Sub mnuFileExit_Click()
    ' Close the database and exit the program
    Goodbye
End Sub

Private Sub mnuFileNew_Click()
    
    Dim dbWell As Database
    Dim rsWell As Recordset
    
    ' Open the well table
    Set dbWell = Workspaces(0).OpenDatabase(sDBPathName)
    Set rsWell = dbWell.OpenRecordset("SELECT * FROM [Well Table] ORDER BY [Sequence]")
    
    ' Get the next sequence number
    ' The new sequence number is one larger
    ' than the lowest sequence number for all
    ' of the wells, not just the current one
    On Error Resume Next
        Err.Number = 0
        rsWell.MoveLast
        If Err.Number = 0 Then
            WellID = rsWell.Fields("Sequence").Value + 1
        Else
            WellID = 1
        End If
    On Error GoTo 0

    ' Add a new record to the table
    rsWell.AddNew
    rsWell.Fields("Sequence").Value = WellID
    rsWell.Fields("Well").Value = "Untitled"
    rsWell.Update
    rsWell.Close
    dbWell.Close

    
    WellSelected (True)
    sWellName = "Untitled"
    
    ' Go to the Well Edit screen
    Load frmWellEdit
    frmWellEdit.Caption = "Add Well"
    frmWellEdit.btnCancel.Visible = True
    Call frmWellEdit.Initialise
    frmWellEdit.Show

    
End Sub

Private Sub mnuFileOpen_Click()
    
    ' The user must select a well before the
    ' well edit screen can be enabled
    frmSelectWell.Show 1
    WellSelected (True)
    
End Sub

Private Sub mnuHelpAbout_Click()
    frmSplash.Show 1
    Unload frmSplash
End Sub



