VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmBkupRestore 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Backup / Restore "
   ClientHeight    =   4284
   ClientLeft      =   2760
   ClientTop       =   3756
   ClientWidth     =   7356
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4284
   ScaleWidth      =   7356
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog file1 
      Left            =   5040
      Top             =   2880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdHelp 
      Caption         =   "Help"
      Height          =   375
      Left            =   6240
      TabIndex        =   7
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6240
      TabIndex        =   5
      Top             =   3720
      Width           =   975
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Next..."
      Height          =   375
      Left            =   5040
      TabIndex        =   4
      Top             =   3720
      Width           =   975
   End
   Begin VB.Frame fraRestoreOptions 
      Caption         =   "Backup / Restore Options:-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   120
      TabIndex        =   1
      Top             =   2760
      Width           =   3615
      Begin VB.OptionButton optUserBackup 
         Caption         =   "Browse to a filename to BACKUP to"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   3015
      End
      Begin VB.OptionButton optUserRestored 
         Caption         =   "Browse to a file to RESTORE from"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   3372
      End
      Begin VB.OptionButton optAutoBkup 
         Caption         =   "Restore from Automatic Backup"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   3375
      End
   End
   Begin TrueDBGrid80.TDBGrid tdbgAuto 
      Height          =   2415
      Left            =   120
      OleObjectBlob   =   "frmBkupRestore.frx":0000
      TabIndex        =   0
      Top             =   120
      Width           =   7095
   End
End
Attribute VB_Name = "frmBkupRestore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit







Private Sub cmdCancel_Click()
  Unload Me
End Sub

Private Sub cmdHelp_Click()
  frmBkupRestoreHelp.Show vbModal
End Sub

Private Sub cmdOK_Click()
On Error GoTo err_handler

  Dim fName As String
  Dim i As Integer
  Dim db As dao.Database
  

  If optAutoBkup Then
    i = MsgBox("Restore Well.mdb from " & tdbgAuto.Columns(0) & "?", vbQuestion + vbYesNo, _
      "Confirm Restore")
    If i = vbNo Then Exit Sub
    Screen.MousePointer = 11
    CloseDatabases
    If Dir(sdbpathname) <> "" Then Kill sdbpathname
    fName = tdbgAuto.Columns(4)
    FileCopy fName, sdbpathname
    Screen.MousePointer = 0
    MsgBox "Well.mdb was successfully restored from " & fName
  ElseIf optUserRestored Then
    file1.CancelError = True
    file1.DialogTitle = "Select Access File to Restore FROM"
    file1.Filter = "Access (*.mdb)|*.mdb"
    file1.Flags = cdlOFNFileMustExist Or cdlOFNHideReadOnly
    file1.ShowOpen
    
    If Len(file1.FileName) > 0 Then
      fName = file1.FileName
      
      If fName = sdbpathname Then
        MsgBox "File cannot be copied to itself."
        Exit Sub
      End If
      
      If fName = sDBAutoText Or InStr(UCase(fName), "AUTOTEXT.MDB") > 0 Then
        MsgBox "This file is not valid."
        Exit Sub
      End If
      
      i = MsgBox("Restore Well.mdb from " & fName & "?", vbQuestion + vbYesNo, _
        "Confirm Restore")
        
      If i = vbNo Then Exit Sub
      Screen.MousePointer = 11
      CloseDatabases
      If Dir(sdbpathname) <> "" Then Kill sdbpathname
      FileCopy fName, sdbpathname
      Screen.MousePointer = 0
      MsgBox "Well.mdb was successfully restored from " & fName
    End If
  ElseIf optUserBackup Then
    file1.CancelError = True
    file1.DialogTitle = "File name to BACKUP to:-"
    file1.Filter = "Access (*.mdb)|*.mdb"
    file1.Flags = cdlOFNOverwritePrompt Or cdlOFNNoReadOnlyReturn
    file1.ShowSave
    
    If Len(file1.FileName) > 0 Then
      fName = file1.FileName
      
      If fName = sdbpathname Then
        MsgBox "File cannot be copied to itself."
        Exit Sub
      End If
      
      If fName = sDBAutoText Or InStr(UCase(fName), "AUTOTEXT.MDB") > 0 Then
        MsgBox "This file is not valid."
        Exit Sub
      End If
      
      i = MsgBox("Backup Well.mdb to " & fName & "?", vbQuestion + vbYesNo, _
        "Confirm Backup")
      If i = vbNo Then Exit Sub
      Screen.MousePointer = 11
      CloseDatabases
      If Dir(fName) <> "" Then Kill fName
      Set db = OpenDatabase(sdbpathname, True)
      db.MakeReplica fName, "Replica of Well.mdb"
      Screen.MousePointer = 0
      MsgBox "Well.mdb was successfully backed up to " & fName
    End If
 End If
    
 Unload Me
 
 
exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = cdlCancel Then 'user cancelled
    Err.Clear
    Resume exit_sub
  Else
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmBkupRestore.Form_Load:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmBkupRestore.Form_Load:  " & Err.Description
    Resume exit_sub
  End If
  
End Sub

Private Sub Form_Load()
On Error GoTo err_handler

'variables required
 Dim r As Long
 Dim hFile As Long
 Dim fName As String
 Dim NextFile As String
 Dim dbWell As XArrayDB
 Dim i As Integer, n As Integer
 Dim curpath As Variant
 
 
'structures required
 Dim OFS As OFSTRUCT
 Dim SYS_TIME As SYSTEMTIME
 Dim FT_CREATE As FILETIME
 Dim FT_ACCESS As FILETIME
 Dim FT_WRITE As FILETIME
 Dim NEW_TIME As FILETIME
 
'###### take out when debugged!
 Dim sdbpathname As String
 sdbpathname = App.Path & "\Well.mdb"
'######
 
 
'Get file names and dates of compacted databases
 Set dbWell = New XArrayDB
 dbWell.ReDim 1, 0, 0, 4
 
 curpath = CurDir
 ChDir App.Path
 
    
 For i = 1 To 10
 
'  assign the filename
   fName = App.Path & "\Well." & Format(i, "000")
 
   If Dir(fName) <> "" Then
 
     dbWell.AppendRows
   
'    open the file
     hFile = OpenFile(fName, OFS, OF_READWRITE)

'    get the FILETIME info for the created,
'    accessed and last write info
     r = GetFileTime(hFile, FT_CREATE, FT_ACCESS, FT_WRITE)

     dbWell(i, 0) = Mid(fName, InStr(fName, "Well"))
     dbWell(i, 1) = Format(GetLocalFileDateTime(FT_CREATE), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 2) = Format(GetLocalFileDateTime(FT_ACCESS), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 3) = Format(GetLocalFileDateTime(FT_WRITE), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 4) = fName
'    close the file
     r = CloseHandle(hFile)
    
   Else
     NextFile = fName
     Exit For
   End If
  
   n = i
   
 Next
 
'sort on modified date
 dbWell.QuickSort 1, dbWell.UpperBound(1), 2, XORDER_ASCEND, XTYPE_DATE
 
 
'initialise grid
 tdbgAuto.Array = dbWell
 
'select the most recent backup
 tdbgAuto.MoveLast

 optAutoBkup = True

 Centre Me
 
 
exit_sub:
    Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmBkupRestore.Form_Load:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmBkupRestore.Form_Load:  " & Err.Description
  Resume exit_sub
     
 
End Sub

