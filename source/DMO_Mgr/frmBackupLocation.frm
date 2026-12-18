VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBackupLocation 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Backup Location"
   ClientHeight    =   8055
   ClientLeft      =   8085
   ClientTop       =   2670
   ClientWidth     =   8145
   Icon            =   "frmBackupLocation.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8055
   ScaleWidth      =   8145
   ShowInTaskbar   =   0   'False
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   7380
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   14
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmBackupLocation.frx":000C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmBackupLocation.frx":010E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmBackupLocation.frx":0210
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtFile 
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
      Left            =   1320
      TabIndex        =   2
      Top             =   6450
      Width           =   3975
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   6195
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   7905
      _ExtentX        =   13944
      _ExtentY        =   10927
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      Appearance      =   1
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
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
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
      Left            =   6810
      TabIndex        =   6
      Top             =   7530
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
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
      Left            =   5430
      TabIndex        =   5
      Top             =   7530
      Width           =   1215
   End
   Begin VB.Label lblSelectedFile 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   1320
      TabIndex        =   4
      Top             =   6930
      Width           =   6705
   End
   Begin VB.Label Label2 
      Caption         =   "Selected file:"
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
      Left            =   120
      TabIndex        =   3
      Top             =   6930
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "File name:"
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
      Left            =   120
      TabIndex        =   1
      Top             =   6510
      Width           =   825
   End
End
Attribute VB_Name = "frmBackupLocation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DRIVE_REMOVABLE = 2
Private Const DRIVE_FIXED = 3
Private Const DRIVE_REMOTE = 4
Private Const DRIVE_CDROM = 5  'can be a CD or a DVD
Private Const DRIVE_RAMDISK = 6
      
Private Declare Function GetLogicalDriveStrings Lib "kernel32" _
     Alias "GetLogicalDriveStringsA" _
    (ByVal nBufferLength As Long, _
     ByVal lpBuffer As String) As Long

Private Declare Function GetDriveType Lib "kernel32" _
     Alias "GetDriveTypeA" _
    (ByVal nDrive As String) As Long

Dim sSelectedPath As String


Public BackupPath As String
Public DialogResult As Boolean
Public IsSnaphotPathMode As Boolean


Private Sub CancelButton_Click()
   DialogResult = False
   Me.Hide
End Sub

Private Sub Form_Activate()
   TreeView1.SetFocus
End Sub


Private Sub Form_Load()

   Dim sAllDrives As String
   Dim sDrvType As String
   Dim sDrives() As String
   Dim cnt As Long
   
   Dim sStartPath As String
Dim spath As String
Dim sName As String
Dim sKey As String
Dim oNode As Node
Dim lFileAttrib As Long
Dim oRegistry As SQLDMO.Registry2
Dim sFolders() As String
Dim iFolder As Long
Dim nFolders As Long
Dim sMatchFolder As String

   On Error GoTo err_handler
   DialogResult = False
   TreeView1.ImageList = ImageList1
   
   On Error Resume Next
   If Not Me.IsSnaphotPathMode Then
      Set oRegistry = Nothing
      Set oRegistry = objServer.Registry
      sStartPath = oRegistry.BackupDirectory
   Else
      sStartPath = objServer.Replication.Distributor.DistributionPublishers(1).DistributionWorkingDirectory
      Me.Caption = "Snapshot Location"
   End If
   'sStartPath = objServer.Registry.SQLRootPath & "\BACKUP"
   
   On Error GoTo err_handler
   
  'get the list of all drives
   sAllDrives = GetDriveString()
   'objServer.Registry.SQLDataRoot & "\DATA\"
   
  'Change nulls to spaces, then trim.
  'This is required as using Split()
  'with Chr$(0) alone adds two additional
  'entries to the array drives at the end
  'representing the terminating characters.
   sAllDrives = Replace$(sAllDrives, Chr$(0), Chr$(32))
   sDrives() = Split(Trim$(sAllDrives), Chr$(32))

   For cnt = LBound(sDrives) To UBound(sDrives)
      If GetDriveType(sDrives(cnt)) = DRIVE_FIXED Then
         sKey = sDrives(cnt)
         Set oNode = TreeView1.Nodes.Add(, , sKey, sDrives(cnt), 1)
         
         BuildFolderList oNode
      End If
   Next
   

   sFolders = Split(sStartPath, "\")
   sFolders(0) = sFolders(0) & "\"
   sFolders(0) = Replace(sFolders(0), "\\", "\")
   
   'Plonk at start path
   Set oNode = TreeView1.Nodes(1)
   sMatchFolder = UCase(sFolders(0))
   Do While oNode.Text <> sMatchFolder
      Set oNode = oNode.Next
   Loop

   nFolders = UBound(sFolders)
   For iFolder = 1 To nFolders
      sMatchFolder = sFolders(iFolder)
      If oNode.Children > 0 Then
         Set oNode = oNode.Child
      End If
      Do While oNode.Text <> sMatchFolder 'sFolders(iFolder) '"Program Files"
         Set oNode = oNode.Next
      Loop
      Call TreeView1_Expand(oNode)
   Next
   
   
   Set TreeView1.SelectedItem = oNode
   oNode.Selected = True
   If oNode.Children > 0 Then
      oNode.Child.EnsureVisible
   End If
   Call TreeView1_NodeClick(oNode)

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
   
End Sub


Private Function GetDriveString() As String

  'Used by both demos
  
  'returns string of available
  'drives each separated by a null
   Dim sBuff As String
   
  'possible 26 drives, three characters
  'each plus a trailing null for each
  'drive letter and a terminating null
  'for the string
   sBuff = Space$((26 * 4) + 1)
  
  If GetLogicalDriveStrings(Len(sBuff), sBuff) Then

     'just trim off the trailing spaces - leave the nulls
      GetDriveString = Trim$(sBuff)
      
   End If

End Function


Private Function GetDriveDescription(RootPathName) As String
 
  'Used by both demos
  
  'Passed is the drive to check.
  'Returned is the type of drive.
   Select Case GetDriveType(RootPathName)
      Case 0: GetDriveDescription = "The drive type cannot be determined"
      Case 1: GetDriveDescription = "The root directory does not exist"

      Case DRIVE_REMOVABLE:
          Select Case Left$(RootPathName, 1)
              Case "a", "b": GetDriveDescription = "Floppy drive"
              Case Else: GetDriveDescription = "Removable drive"
          End Select

      Case DRIVE_FIXED:   GetDriveDescription = "Hard drive; can not be removed"
      Case DRIVE_REMOTE:  GetDriveDescription = "Remote (network) drive"
      Case DRIVE_CDROM:   GetDriveDescription = "Optical drive (CD or DVD)"
      Case DRIVE_RAMDISK: GetDriveDescription = "RAM disk"
   End Select
  
End Function


Private Sub Form_Resize()
   TreeView1.Width = Me.ScaleWidth - TreeView1.Left - (Screen.TwipsPerPixelX * 6)
   
   'txtFile.Width = Me.ScaleWidth - txtFile.Left - (Screen.TwipsPerPixelX * 6)
   lblSelectedFile.Width = Me.ScaleWidth - lblSelectedFile.Left - (Screen.TwipsPerPixelX * 6)
End Sub

Private Sub OKButton_Click()
   If Trim$(txtFile.Text) = "" Then
      MsgBox "No backup file selected", vbExclamation, "Backup Location"
   End If
   DialogResult = True
   BackupPath = sSelectedPath & "\" & txtFile.Text
   BackupPath = Replace(BackupPath, "\\", "\")
   Me.Hide
   
End Sub

Private Sub TreeView1_Expand(ByVal Node As MSComctlLib.Node)
   If Node.Children = 1 Then
      If Node.Child.Text = "Empty" Then
         TreeView1.Nodes.Remove Node.Child.Index
         BuildFolderList Node
      End If
   End If
End Sub


Private Sub BuildFolderList(ByVal parentNode As Node)
Dim spath As String
Dim sName As String
Dim oNode As Node
Dim lFileAttrib As Long
Dim sParent As String

   Screen.MousePointer = vbHourglass

   'Build path to folder
   spath = parentNode.Text
   Set oNode = parentNode
   Do While (Not (oNode.Parent Is Nothing))
      Set oNode = oNode.Parent
      spath = oNode.Text & "\" & spath
   Loop
   spath = spath & "\"
   spath = Replace(spath, "\\", "\")
   
   ' Display the names in {parentNode} that represent directories.
   sName = Dir(spath, vbDirectory)   ' Retrieve the first entry.
   Do While sName <> ""   ' Start the loop.
      ' Ignore the current directory and the encompassing directory.
      If sName <> "." And sName <> ".." Then
         ' Use bitwise comparison to make sure MyName is a directory.
         If (GetAttr(spath & sName) And vbDirectory) = vbDirectory Then
            If (lFileAttrib And vbReadOnly) <> vbReadOnly Then
               If (lFileAttrib And vbSystem) <> vbSystem Then
                  If (lFileAttrib And vbHidden) <> vbHidden Then
                     Set oNode = TreeView1.Nodes.Add(parentNode, tvwChild, , sName, 1)       ' Display entry only if it
                     TreeView1.Nodes.Add oNode, tvwChild, , "Empty"       ' Display entry only if it
                  End If
               End If
            End If
         End If                                 ' it represents a directory.
      End If
      sName = Dir   ' Get next entry.
   Loop
         
   If Not Me.IsSnaphotPathMode Then
      ' Display the names in {parentNode} that represent files
      sName = Dir(spath, vbNormal)     ' Retrieve the first entry.
      Do While sName <> ""   ' Start the loop.
         ' Ignore the current directory and the encompassing directory.
         If sName <> "." And sName <> ".." Then
            ' Use bitwise comparison to make sure MyName is a file.
            lFileAttrib = GetAttr(spath & sName)
            If (lFileAttrib And vbDirectory) <> vbDirectory Then
               If (lFileAttrib And vbReadOnly) <> vbReadOnly Then
                  If (lFileAttrib And vbSystem) <> vbSystem Then
                     If (lFileAttrib And vbHidden) <> vbHidden Then
                        Set oNode = TreeView1.Nodes.Add(parentNode, tvwChild, , sName, 3)       ' Display entry only if it
                     End If
                  End If
               End If
            End If
            
         End If
         sName = Dir   ' Get next entry.
      Loop
   End If
   
   Screen.MousePointer = vbDefault
         
End Sub


Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
Dim spath As String
Dim oNode As Node

   'Build path to folder
   If Node.Image <> 3 Then
      spath = Node.Text
   End If
   Set oNode = Node
   Do While (Not (oNode.Parent Is Nothing))
      Set oNode = oNode.Parent
      spath = oNode.Text & "\" & spath
   Loop
   
   If Node.Image = 3 Then
      txtFile.Text = Node.Text
   End If
   
   sSelectedPath = spath
   spath = Replace(spath, "\\", "\")
   
   'If Node.Image <> 3 Then
      spath = spath & "\" & txtFile.Text
   'End If
   spath = Replace(spath, "\\", "\")
   
   lblSelectedFile.Caption = spath
End Sub


Private Sub txtFile_Change()
Dim spath As String

   spath = sSelectedPath & "\" & txtFile.Text
   spath = Replace(spath, "\\", "\")
   
   lblSelectedFile.Caption = spath
End Sub
