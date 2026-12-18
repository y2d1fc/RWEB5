VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmNewDB 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Database Properties -"
   ClientHeight    =   3780
   ClientLeft      =   5115
   ClientTop       =   3435
   ClientWidth     =   8460
   Icon            =   "frmNewDB.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   8460
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtLogFilePhys 
      Height          =   315
      Left            =   1570
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   2640
      Width           =   6615
   End
   Begin VB.TextBox txtDataFilePhys 
      Height          =   315
      Left            =   1570
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   1440
      Width           =   6615
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   3060
      Top             =   3210
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmNewDB.frx":000C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Enabled         =   0   'False
      Height          =   615
      Left            =   120
      ScaleHeight     =   555
      ScaleWidth      =   705
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   120
      Width           =   765
   End
   Begin VB.Frame Frame2 
      Caption         =   "Transaction Log:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   120
      TabIndex        =   8
      Top             =   2040
      Width           =   8235
      Begin VB.Label Label5 
         Caption         =   "File Name:"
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
         Left            =   210
         TabIndex        =   11
         Top             =   270
         Width           =   1065
      End
      Begin VB.Label Label4 
         Caption         =   "Location:"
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
         Left            =   210
         TabIndex        =   10
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label lblLogFile 
         BorderStyle     =   1  'Fixed Single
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
         Left            =   1470
         TabIndex        =   9
         Top             =   240
         Width           =   3675
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Data File:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   8235
      Begin VB.Label lblDataFile 
         BorderStyle     =   1  'Fixed Single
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
         Left            =   1470
         TabIndex        =   7
         Top             =   240
         Width           =   3765
      End
      Begin VB.Label Label2 
         Caption         =   "File Name:"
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
         Left            =   210
         TabIndex        =   6
         Top             =   270
         Width           =   1065
      End
      Begin VB.Label Label3 
         Caption         =   "Location:"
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
         Left            =   210
         TabIndex        =   5
         Top             =   630
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdCancel 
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
      Left            =   7170
      TabIndex        =   3
      Top             =   3270
      Width           =   1155
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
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
      Left            =   5910
      TabIndex        =   2
      Top             =   3270
      Width           =   1155
   End
   Begin VB.TextBox txtDataFile 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   0
      Top             =   240
      Width           =   3675
   End
   Begin VB.Label Label1 
      Caption         =   "Name:"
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
      Left            =   990
      TabIndex        =   1
      Top             =   300
      Width           =   855
   End
End
Attribute VB_Name = "frmNewDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private sSqlDataPath As String

Public IsCancel As Boolean

Private Sub cmdCancel_Click()
   Unload Me
End Sub


Private Sub cmdOK_Click()
   SaveDatabase
   IsCancel = False
   Unload Me
End Sub


Private Sub Form_Load()
   sSqlDataPath = objServer.Registry.SQLDataRoot & "\DATA\"
   
     txtDataFilePhys.BackColor = vbButtonFace
     txtLogFilePhys.BackColor = vbButtonFace
   
   'Picture1.Picture = ImageList1.ListImages(1).Draw(Picture1.hDC)
   'ImageList1.ListImages(1).Draw (Picture1.hDC)
   
   Picture1.BorderStyle = vbBSNone  'No border
   'Picture1.Picture = ImageList1.ListImages(1).ExtractIcon '(.Draw (Picture1.hDC)
   Picture1.Picture = ImageList1.ListImages(1).ExtractIcon '(.Draw (Picture1.hDC)
   Picture1.AutoSize = True
   IsCancel = True
   
End Sub




Private Sub txtDataFile_Change()
Dim sBuf As String
    
   sBuf = Trim$(txtDataFile.Text)
   
   Me.Caption = "Database Properties - " & sBuf
   
   If Len(sBuf) Then
      lblDataFile.Caption = sBuf & "_Dat"
      txtDataFilePhys.Text = sSqlDataPath & sBuf & ".MDF"
      
      lblLogFile.Caption = sBuf & "_Log"
      txtLogFilePhys.Text = sSqlDataPath & sBuf & ".LDF"
   Else
      lblDataFile.Caption = ""
      txtDataFilePhys.Text = ""
      lblLogFile.Caption = ""
      txtLogFilePhys.Text = ""
   End If
   'Flex(0).TextMatrix(1, 0) = optFile(0).sFileN
   'Flex(0).TextMatrix(1, 1) = optFile(0).sFilePos
End Sub


Private Sub SaveDatabase()
Dim lErr As Long, sErr As String
Dim oDB As SQLDMO.Database
Dim oDBFileData As SQLDMO.DBFile
Dim oLogFile As SQLDMO.LogFile
    
    
    Screen.MousePointer = vbHourglass
    
    'If Len(Trim$(tDati(0).Text)) = 0 Then
    '    lErr = 424
    '    On Local Error Resume Next
    '    Err.Raise lErr
    '    sErr = Err.Description
    '    On Local Error GoTo 0
    'ElseIf Len(Trim$(optFile(0).sFileN)) = 0 Or Len(Trim$(optFile(0).sFilePos)) = 0 Or Len(Trim$(optFile(1).sFileN)) = 0 Or Len(Trim$(optFile(1).sFilePos)) = 0 Then
    '    lErr = 380
    '    On Local Error Resume Next
    '    Err.Raise lErr
    '    sErr = Err.Description
    '    On Local Error GoTo 0
    'ElseIf Val(optFile(0).lInitSize) < 1 Or Val(optFile(1).lInitSize) < 1 Then
    '    lErr = 327
    '    On Local Error Resume Next
    '    Err.Raise lErr
    '    sErr = Err.Description
    '    On Local Error GoTo 0
    'End If
    '
    'If lErr = 0 Then
        'If Not bOldDB Then
            Set oDB = New SQLDMO.Database
            Set oDBFileData = New SQLDMO.DBFile
            Set oLogFile = New SQLDMO.LogFile
            
            oDB.Name = txtDataFile.Text  'sDBName
            
            oDBFileData.Name = lblDataFile.Caption 'optFile(0).sFileN
            oDBFileData.PhysicalName = txtDataFilePhys.Text 'optFile(0).sFilePos
            oDBFileData.PrimaryFile = True
            oDBFileData.Size = 10 'optFile(0).lInitSize
            
            'If optFile(0).bAutoG Then
            '    oDBFileData.FileGrowthType = IIf(optFile(0).bPercent, SQLDMOGrowth_Percent, SQLDMOGrowth_MB)
            '    oDBFileData.FileGrowth = optFile(0).lGrow
            '    If optFile(0).bMaxG Then oDBFileData.MaximumSize = optFile(0).lREstrictG
            'End If
            On Local Error Resume Next
            oDB.FileGroups("PRIMARY").DBFiles.Add oDBFileData
            lErr = Err.Number
            sErr = Err.Description
            On Local Error GoTo 0
            
            If lErr = 0 Then
                oLogFile.Name = lblLogFile 'optFile(1).sFileN
                oLogFile.PhysicalName = txtLogFilePhys 'optFile(1).sFilePos
                oLogFile.Size = 2 'optFile(1).lInitSize
                
                'If optFile(1).bAutoG Then
                '    oLogFile.FileGrowthType = IIf(optFile(1).bPercent, SQLDMOGrowth_Percent, SQLDMOGrowth_MB)
                '    oLogFile.FileGrowth = optFile(1).lGrow
                '    If optFile(1).bMaxG Then oLogFile.MaximumSize = optFile(1).lREstrictG
                'End If
                On Local Error Resume Next
                oDB.TransactionLog.LogFiles.Add oLogFile
                lErr = Err.Number
                sErr = Err.Description
                On Local Error GoTo 0
            End If
            
            If lErr = 0 Then
                On Local Error Resume Next
                objServer.Databases.Add oDB
                lErr = Err.Number
                sErr = Err.Description
                On Local Error GoTo 0
            End If
            'If lErr = 0 Then bOldDB = True
        'Else
        '    On Local Error Resume Next
        '    Set oDB = objServer.Databases(sDBName)
        '    lErr = Err.Number
        '    sErr = Err.Description
        '    On Local Error GoTo 0
        '
        '    If lErr = 0 Then
        '        On Local Error GoTo ErrTrap
        '        With oDB
        '            'Data
        '            If .FileGroups("PRIMARY").DBFiles(1).Size < Val(optFile(0).lInitSize) Then
        '                .FileGroups("PRIMARY").DBFiles(1).Size = Val(optFile(0).lInitSize)
        '            End If
        '
        '            If optFile(0).bAutoG Then
        '                .FileGroups("PRIMARY").DBFiles(1).FileGrowthType = IIf(optFile(0).bPercent, SQLDMOGrowth_Percent, SQLDMOGrowth_MB)
        '                .FileGroups("PRIMARY").DBFiles(1).FileGrowth = optFile(0).lGrow
        '                If optFile(0).bMaxG Then
        '                    .FileGroups("PRIMARY").DBFiles(1).MaximumSize = optFile(0).lREstrictG
        '                Else
        '                    .FileGroups("PRIMARY").DBFiles(1).MaximumSize = 0 ' -1
        '                End If
        '            Else
        '                .FileGroups("PRIMARY").DBFiles(1).FileGrowth = 0
        '                .FileGroups("PRIMARY").DBFiles(1).MaximumSize = 0 ' -1
        '            End If
        '
        '            'Log
        '            If .TransactionLog.LogFiles(1).Size < Val(optFile(1).lInitSize) Then
        '                .TransactionLog.LogFiles(1).Size = Val(optFile(1).lInitSize)
        '            End If
        '
        '            If optFile(1).bAutoG Then
        '                .TransactionLog.LogFiles(1).FileGrowthType = IIf(optFile(1).bPercent, SQLDMOGrowth_Percent, SQLDMOGrowth_MB)
        '                .TransactionLog.LogFiles(1).FileGrowth = optFile(1).lGrow
        '                If optFile(1).bMaxG Then
        '                    .TransactionLog.LogFiles(1).MaximumSize = optFile(1).lREstrictG
        '                Else
        '                    .TransactionLog.LogFiles(1).MaximumSize = 0 '-1
        '                End If
        '            Else
        '                '.FileGroups(1).DBFiles(1).FileGrowth = 0
        '                .TransactionLog.LogFiles(1).FileGrowth = 0 '-1
        '                .TransactionLog.LogFiles(1).MaximumSize = 0 '-1
        '            End If
        '            On Local Error GoTo 0
        '        End With
        '    End If
        'End If
    'End If
   
    Screen.MousePointer = vbDefault
    If lErr <> 0 Then
        'MsgBox "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
        ErrorMessage lErr, sErr, Me.Name & ".SaveDatabase"
    Else
        'objServer.Databases.Refresh True
        'LoadDB sDBName
        'bRefreshData = False
        'Set tStrip.SelectedItem = tStrip.Tabs(1)
        'bRefreshData = True
    End If
    
ExitHere:
    Set oDBFileData = Nothing
    Set oLogFile = Nothing
    Set oDB = Nothing

    Exit Sub

ErrTrap:
    
    Screen.MousePointer = vbDefault
    ErrorMessage Err.Number, Err.Description, Me.Name & ".SaveDatabase"

End Sub

Private Sub txtDataFilePhys_DblClick()
  txtDataFilePhys.Locked = False
  txtDataFilePhys.BackColor = vbWindowBackground
End Sub

Private Sub txtDataFilePhys_LostFocus()
  txtDataFilePhys.Locked = True
  txtDataFilePhys.BackColor = vbButtonFace
End Sub

Private Sub txtLogFilePhys_DblClick()
  txtLogFilePhys.Locked = False
  txtLogFilePhys.BackColor = vbWindowBackground
End Sub

Private Sub txtLogFilePhys_LostFocus()
  txtLogFilePhys.Locked = True
  txtLogFilePhys.BackColor = vbButtonFace
End Sub
