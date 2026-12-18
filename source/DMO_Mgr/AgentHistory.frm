VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AgentHistory 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Agent History"
   ClientHeight    =   6645
   ClientLeft      =   1260
   ClientTop       =   3750
   ClientWidth     =   7980
   Icon            =   "AgentHistory.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6645
   ScaleWidth      =   7980
   ShowInTaskbar   =   0   'False
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   6360
      Top             =   5730
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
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
      Left            =   4710
      TabIndex        =   12
      Top             =   5760
      Width           =   1395
   End
   Begin MSComctlLib.ImageList imlAgent 
      Left            =   180
      Top             =   5130
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":000C
            Key             =   "imgAgentNotRunning"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":055E
            Key             =   "imgAgentRunning"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":0AB0
            Key             =   "imgAgentRunningError"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1002
            Key             =   "imgAgentRunningRetry"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1114
            Key             =   "imgSubscriptionAgentNotRunning"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1226
            Key             =   "imgSubscriptionAgentRunning"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1338
            Key             =   "imgSubscriptionAgentRunningError"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":144A
            Key             =   "imgSubscriptionAgentRunningRetry"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":155C
            Key             =   "imgSnapshotAgentNotRunning"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":166E
            Key             =   "imgSnapshotAgentRunning"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1780
            Key             =   "imgSnapshotAgentRunningError"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentHistory.frx":1892
            Key             =   "imgSnapshotAgentRunningRetry"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwHistory 
      Height          =   2640
      Left            =   120
      TabIndex        =   11
      Top             =   2250
      Width           =   7725
      _ExtentX        =   13626
      _ExtentY        =   4657
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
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
      NumItems        =   0
   End
   Begin VB.TextBox txtSubscription 
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5250
      Locked          =   -1  'True
      TabIndex        =   9
      Text            =   "txtSubscription"
      Top             =   540
      Visible         =   0   'False
      Width           =   2550
   End
   Begin VB.TextBox txtPublication 
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1305
      Locked          =   -1  'True
      TabIndex        =   7
      Text            =   "txtPublication"
      Top             =   540
      Width           =   2550
   End
   Begin VB.TextBox txtAgentName 
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5250
      Locked          =   -1  'True
      TabIndex        =   5
      Text            =   "txtAgentName"
      Top             =   150
      Width           =   2550
   End
   Begin VB.TextBox txtPublisher 
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1305
      Locked          =   -1  'True
      TabIndex        =   3
      Text            =   "MIKEM txtPublisher"
      Top             =   150
      Width           =   2550
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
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
      Height          =   375
      Left            =   3150
      TabIndex        =   1
      Top             =   5760
      Width           =   1395
   End
   Begin VB.CommandButton cmdDetails 
      Caption         =   "Session Details"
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
      Left            =   1590
      TabIndex        =   0
      Top             =   5760
      Width           =   1395
   End
   Begin VB.Label Label5 
      Caption         =   $"AgentHistory.frx":19A4
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   10
      Top             =   1680
      Width           =   7395
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      X1              =   300
      X2              =   5640
      Y1              =   1140
      Y2              =   1140
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   135
      X2              =   7800
      Y1              =   1020
      Y2              =   1020
   End
   Begin VB.Label lblSubscription 
      AutoSize        =   -1  'True
      Caption         =   "&Subscription:"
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
      Left            =   4005
      TabIndex        =   8
      Top             =   585
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.Label lblPublication 
      AutoSize        =   -1  'True
      Caption         =   "P&ublication:"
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
      Left            =   135
      TabIndex        =   6
      Top             =   585
      Width           =   825
   End
   Begin VB.Label lblAgentName 
      AutoSize        =   -1  'True
      Caption         =   "&Agent:"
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
      Left            =   4005
      TabIndex        =   4
      Top             =   210
      Width           =   495
   End
   Begin VB.Label lblPublisher 
      AutoSize        =   -1  'True
      Caption         =   "&Publisher:"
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
      Left            =   135
      TabIndex        =   2
      Top             =   210
      Width           =   705
   End
End
Attribute VB_Name = "AgentHistory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public sPublisher As String
Public sAgentName As String
Public sPublication As String
Public sSubscription As String

Private lPixelFactorX As Long
Private lPixelFactorY As Long

Private bMerge As Boolean
Private bSnapshot As Boolean

Private nMaxDelay As Long
Private nDelay As Long


Public Sub ShowMergeAgent()
Dim objQueryResults As SQLDMO.QueryResults
Dim lTrans As Long
Dim lMin As Long
Dim lHour As Long
Dim lSec As Long
Dim lDuration As Long
Dim fRate As Single
Dim objColHeader As MSComctlLib.ColumnHeader
Dim objListItem As MSComctlLib.ListItem
Dim objListSubItem As MSComctlLib.ListSubItem
Dim lRows As Long
Dim lStatus As Long

    bMerge = True
    bSnapshot = False
    
    Me.Caption = "Merge Agent History"
    
    txtPublisher.Text = sPublisher
    txtPublication.Text = sPublication
    txtAgentName.Text = sAgentName
    txtSubscription.Text = sSubscription
    
    txtSubscription.Visible = True
    lblSubscription.Visible = True
    
    With lvwHistory
        '.Icons = imlAgent
        .SmallIcons = imlAgent
        .ColumnHeaders.Clear
        .ListItems.Clear
        .Visible = True
        
        .View = lvwReport 'vwView
        'If .View = lvwIcon Then
        '    .Sorted = False
        'Else
            .Sorted = True
        'End If
        .Arrange = lvwAutoTop
        
        Set objColHeader = .ColumnHeaders.Add(, , "", 345, lvwColumnLeft)  'objColHeader.Width = ListView1.Width / 2
        .ColumnHeaders.Add , , "# Actions", 870 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Last message of session", 4454 ', , lvwColumnLeft,  "imgTable"
        .ColumnHeaders.Add , , "Start Time", 1890
        .ColumnHeaders.Add , , "End Time", 1890
        .ColumnHeaders.Add , , "Duration (secs)", 1275
        .ColumnHeaders.Add , , "Delivery Rate (rows/sec)", 1950
        .ColumnHeaders.Add , , "Inserts at Publisher", 1260
        .ColumnHeaders.Add , , "Updates at Publisher", 1260
        .ColumnHeaders.Add , , "Deletes at Publisher", 1260
        .ColumnHeaders.Add , , "Conflicts at Publisher", 1260
        .ColumnHeaders.Add , , "Inserts at Subscriber", 1260
        .ColumnHeaders.Add , , "Updates at Subscriber", 1260
        .ColumnHeaders.Add , , "Deletes at Subscriber", 1260
        .ColumnHeaders.Add , , "Conflicts at Subscriber", 1260
        
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumMergeAgentSessions(sAgentName, SQLDMOSession_All, 0)
        
'**** IF ERROR
'?objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumAgentErrorRecords(7).GetColumnString(2,6)
'****
        
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 1)
            Set objListItem = .ListItems.Add(, , , , "imgSubscriptionAgentNotRunning") ', "imgView", "imgView")
            'Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6), , "imgSubscriptionAgentNotRunning")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgAgentRunningError"
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgAgentRunningRetry"
            Else
                objListItem.SmallIcon = "imgAgentNotRunning"
            End If
            
            'objListItem.SmallIcon = "imgSubsAgentNotRunning"
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 15))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
            
            lDuration = objQueryResults.GetColumnLong(lRows, 5)
            lHour = 0: lMin = 0: lSec = 0
            If lDuration > 3600 Then
                lHour = Int(lDuration / 3600)
                lDuration = lDuration - (lHour * 3600)
            End If
            If lDuration > 60 Then
                lMin = Int(lDuration / 60)
                lDuration = lDuration - (lMin * 60)
            End If
            lSec = lDuration
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            
            fRate = objQueryResults.GetColumnFloat(lRows, 6)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(fRate, "0.0000"))
            
            lTrans = objQueryResults.GetColumnLong(lRows, 7)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 8)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 9)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 10)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
        
            lTrans = objQueryResults.GetColumnLong(lRows, 11)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 12)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 13)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 14)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
        Next

        'ListView1.ZOrder
        
'        Call lvAutosizeControl(lvwHistory)

        'ShowHeaderIcon colNo, imgIndex, showFlag
'        ShowHeaderIcon 0, 0, True
    End With
    
    nDelay = 0
    Timer1.Enabled = True
    
End Sub


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdDetails_Click()

If lvwHistory.SelectedItem Is Nothing Then
    Exit Sub
End If

    Screen.MousePointer = vbHourglass
    
    Load AgentSessionDetails
    
    With AgentSessionDetails
        .sAgentName = sAgentName
        .sPublisher = sPublisher
        .sPublication = sPublication
        .sSubscription = sSubscription
        .sSessionID = Left$(lvwHistory.SelectedItem.SubItems(4), 23)
        
        If bMerge Then
            .ShowMergeAgentDetails
        Else
            .ShowSnapshotAgentDetails
        End If
        
        Screen.MousePointer = vbDefault
        
        .Show vbModal, Me
    End With
    
    Set AgentSessionDetails = Nothing

    Screen.MousePointer = vbDefault
End Sub


Private Sub cmdRefresh_Click()

Screen.MousePointer = vbHourglass

    Timer1.Enabled = False
    
    If bMerge Then
        ShowMergeAgent
    Else
        ShowSnapshotAgent
    End If

    'nDelay = 0
    'Timer1.Enabled = True

Screen.MousePointer = vbDefault

End Sub


Private Sub Form_Load()
    
    nMaxDelay = 10
    nDelay = 0
    
    If Me.ScaleMode = vbTwips Then
        lPixelFactorX = Screen.TwipsPerPixelX
        lPixelFactorY = Screen.TwipsPerPixelY
    Else
        lPixelFactorX = 1
        lPixelFactorY = 1
    End If
    
    Line2.X1 = Line1.X1
    Line2.X2 = Line1.X2
    Line2.Y1 = Line1.Y1 + lPixelFactorY
    Line2.Y2 = Line2.Y1

End Sub


Public Sub ShowSnapshotAgent()
Dim objQueryResults As SQLDMO.QueryResults
Dim lTrans As Long
Dim lMin As Long
Dim lHour As Long
Dim lSec As Long
Dim lDuration As Long
Dim fRate As Single
Dim objColHeader As MSComctlLib.ColumnHeader
Dim objListItem As MSComctlLib.ListItem
Dim objListSubItem As MSComctlLib.ListSubItem
Dim lRows As Long
Dim lStatus As Long

    bMerge = False
    bSnapshot = True
    
    Me.Caption = "Snapshot Agent History"
    
    txtPublisher.Text = sPublisher
    txtPublication.Text = sPublication
    txtAgentName.Text = sAgentName
    'txtSubscription.Text = sSubscription
    
    txtSubscription.Visible = False
    lblSubscription.Visible = False
    
    With lvwHistory
        '.Icons = imlAgent
        .SmallIcons = imlAgent
        .ColumnHeaders.Clear
        .ListItems.Clear
        .Visible = True
        
        .View = lvwReport 'vwView
        'If .View = lvwIcon Then
        '    .Sorted = False
        'Else
            .Sorted = True
        'End If
        .Arrange = lvwAutoTop
        
        Set objColHeader = .ColumnHeaders.Add(, , "", 345, lvwColumnLeft)  'objColHeader.Width = ListView1.Width / 2
        .ColumnHeaders.Add , , "# Actions", 870 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Last message of session", 4454 ', , lvwColumnLeft,  "imgTable"
        .ColumnHeaders.Add , , "Start Time", 1890
        .ColumnHeaders.Add , , "End Time", 1890
        .ColumnHeaders.Add , , "Duration (secs)", 1275
        .ColumnHeaders.Add , , "Delivery Rate (cmds/sec)", 1950
        '.ColumnHeaders.Add , , "# Trans", 1260
        .ColumnHeaders.Add , , "# Cmds", 1260
        
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumSnapshotAgentSessions(sAgentName, SQLDMOSession_All, 0)
        
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 1)
            Set objListItem = .ListItems.Add(, , , , "imgAgentNotRunning") ', "imgView", "imgView")
            'Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6), , "imgSubscriptionAgentNotRunning")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgAgentRunningError"    'Error
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgAgentRunningRetry"
            Else
                objListItem.SmallIcon = "imgAgentNotRunning"
            End If
            
            'objListItem.SmallIcon = "imgSubsAgentNotRunning"
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 8))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
            
            lDuration = objQueryResults.GetColumnLong(lRows, 5)
            lHour = 0: lMin = 0: lSec = 0
            If lDuration > 3600 Then
                lHour = Int(lDuration / 3600)
                lDuration = lDuration - (lHour * 3600)
            End If
            If lDuration > 60 Then
                lMin = Int(lDuration / 60)
                lDuration = lDuration - (lMin * 60)
            End If
            lSec = lDuration
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lHour, "00") & ":" & Format$(lMin, "00") & ":" & Format$(lSec, "00"))
            
            fRate = objQueryResults.GetColumnFloat(lRows, 6)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(fRate, "0.0000"))
            
            'lTrans = objQueryResults.GetColumnLong(lRows, 7)
            'Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
            lTrans = objQueryResults.GetColumnLong(lRows, 7)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(lTrans, "0"))
        Next

        'ListView1.ZOrder
        
'        Call lvAutosizeControl(lvwHistory)

        'ShowHeaderIcon colNo, imgIndex, showFlag
'        ShowHeaderIcon 0, 0, True
    End With
    
    nDelay = 0
    Timer1.Enabled = True
    
End Sub


Private Sub lvwHistory_DblClick()
    cmdDetails_Click
End Sub


Private Sub Timer1_Timer()
    Timer1.Enabled = False
    nDelay = nDelay + 1
    If nDelay < nMaxDelay Then
        Timer1.Enabled = True
        Exit Sub
    End If
    
    cmdRefresh_Click
End Sub
