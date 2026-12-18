VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AgentSessionDetails 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Session Details of XXXX Agent"
   ClientHeight    =   4425
   ClientLeft      =   4125
   ClientTop       =   2280
   ClientWidth     =   7740
   Icon            =   "AgentSessionDetails.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4425
   ScaleWidth      =   7740
   ShowInTaskbar   =   0   'False
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   6360
      Top             =   3930
   End
   Begin VB.CommandButton cmdError 
      Caption         =   "&Error Details"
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
      Left            =   720
      TabIndex        =   3
      Top             =   3960
      Width           =   1215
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
      Left            =   4350
      TabIndex        =   1
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "&Refresh List"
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
      Left            =   2220
      TabIndex        =   0
      Top             =   3960
      Width           =   1215
   End
   Begin MSComctlLib.ListView lvwHistory 
      Height          =   3780
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7725
      _ExtentX        =   13626
      _ExtentY        =   6668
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
   Begin MSComctlLib.ImageList imlAgent 
      Left            =   30
      Top             =   3810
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
            Picture         =   "AgentSessionDetails.frx":000C
            Key             =   "imgAgentNotRunning"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":055E
            Key             =   "imgAgentRunning"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":0AB0
            Key             =   "imgAgentRunningError"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1002
            Key             =   "imgAgentRunningRetry"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1114
            Key             =   "imgSubscriptionAgentNotRunning"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1226
            Key             =   "imgSubscriptionAgentRunning"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1338
            Key             =   "imgSubscriptionAgentRunningError"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":144A
            Key             =   "imgSubscriptionAgentRunningRetry"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":155C
            Key             =   "imgSnapshotAgentNotRunning"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":166E
            Key             =   "imgSnapshotAgentRunning"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1780
            Key             =   "imgSnapshotAgentRunningError"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "AgentSessionDetails.frx":1892
            Key             =   "imgSnapshotAgentRunningRetry"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "AgentSessionDetails"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sPublisher As String
Public sAgentName As String
Public sPublication As String
Public sSubscription As String
Public sSessionID As String

Private lPixelFactorX As Long
Private lPixelFactorY As Long

Private bMerge As Boolean
Private bSnapshot As Boolean


Private nMaxDelay As Long
Private nDelay As Long


Public Sub ShowMergeAgentDetails()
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
    
    Me.Caption = "Session Details of Merge Agent"
    
'    txtPublisher.Text = sPublisher
'    txtPublication.Text = sPublication
'    txtAgentName.Text = sAgentName
'    txtSubscription.Text = sSubscription
    
'    txtSubscription.Visible = True
'    lblSubscription.Visible = True
    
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
        .ColumnHeaders.Add , , "Action message", 4424 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Action time", 2115
        
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumMergeAgentSessionDetails(sAgentName, sSessionID)
        
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 1)
            Set objListItem = .ListItems.Add(, , , , "imgAgentNotRunning") ', "imgView", "imgView")
            'Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6), , "imgSubscriptionAgentNotRunning")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgAgentRunningError"
                objListItem.Tag = objQueryResults.GetColumnString(lRows, 14)
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgAgentRunningRetry"
            Else
                objListItem.SmallIcon = "imgAgentNotRunning"
            End If
            
            'objListItem.SmallIcon = "imgSubsAgentNotRunning"
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
        Next

        'ListView1.ZOrder
        
'        Call lvAutosizeControl(lvwHistory)

        'ShowHeaderIcon colNo, imgIndex, showFlag
'        ShowHeaderIcon 0, 0, True
    End With
    
    If lvwHistory.ListItems.Count > 0 Then
        'lvwHistory.ListItems (1)
        Call lvwHistory_ItemClick(lvwHistory.ListItems(1))
    End If

    nDelay = 0
    Timer1.Enabled = True

End Sub


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdError_Click()
    Load AgentError
    
    With AgentError
        .sAgentName = sAgentName
        .sPublisher = sPublisher
        .sPublication = sPublication
        .sSubscription = sSubscription
        .sLastAction = lvwHistory.SelectedItem.SubItems(1)
        '.sSessionID = Left$(lvwHistory.SelectedItem.SubItems(4), 23)
        .lError = lvwHistory.SelectedItem.Tag
        
        If bMerge Then
            .ShowMergeAgentError
        Else
            .ShowSnapshotAgentError
        End If
        
        .Show vbModal, Me
    End With
    
    Set AgentError = Nothing
End Sub


Private Sub cmdRefresh_Click()
Screen.MousePointer = vbHourglass
    
    If bMerge Then
        ShowMergeAgentDetails
    Else
        ShowSnapshotAgentDetails
    End If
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
    
    cmdError.Enabled = False
    'Line2.X1 = Line1.X1
    'Line2.X2 = Line1.X2
    'Line2.Y1 = Line1.Y1 + lPixelFactorY
    'Line2.Y2 = Line2.Y1
End Sub


Public Sub ShowSnapshotAgentDetails()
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
Dim lError As Long

    bMerge = False
    bSnapshot = True
    
    Me.Caption = "Session Details of Snapshot Agent"
    
'    txtPublisher.Text = sPublisher
'    txtPublication.Text = sPublication
'    txtAgentName.Text = sAgentName
'    txtSubscription.Text = sSubscription
    
'    txtSubscription.Visible = True
'    lblSubscription.Visible = True
    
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
        .ColumnHeaders.Add , , "Action message", 4424 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Action time", 2115
        
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumSnapshotAgentSessionDetails(sAgentName, sSessionID)
        
        For lRows = 1 To objQueryResults.Rows
            lStatus = objQueryResults.GetColumnLong(lRows, 1)
            Set objListItem = .ListItems.Add(, , , , "imgAgentNotRunning") ', "imgView", "imgView")
            'Set objListItem = ListView1.ListItems.Add(, objQueryResults.GetColumnString(lRows, 2), objQueryResults.GetColumnString(lRows, 6), , "imgSubscriptionAgentNotRunning")
            If lStatus = 1 Or lStatus = 3 Then
                objListItem.SmallIcon = "imgAgentRunning"
            ElseIf lStatus = 6 Then
                objListItem.SmallIcon = "imgAgentRunningError"
                objListItem.Tag = objQueryResults.GetColumnString(lRows, 8)
            ElseIf lStatus = 5 Then
                objListItem.SmallIcon = "imgAgentRunningRetry"
            Else
                objListItem.SmallIcon = "imgAgentNotRunning"
            End If
            
            'objListItem.SmallIcon = "imgSubsAgentNotRunning"
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
            Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
        Next

        'ListView1.ZOrder
        
'        Call lvAutosizeControl(lvwHistory)

        'ShowHeaderIcon colNo, imgIndex, showFlag
'        ShowHeaderIcon 0, 0, True
    End With
    
    If lvwHistory.ListItems.Count > 0 Then
        'lvwHistory.ListItems (1)
        Call lvwHistory_ItemClick(lvwHistory.ListItems(1))
    End If

    nDelay = 0
    Timer1.Enabled = True

End Sub


Private Sub Form_Unload(Cancel As Integer)
    Timer1.Enabled = False
End Sub


Private Sub lvwHistory_DblClick()
    If cmdError.Enabled = True Then
        cmdError_Click
    End If
End Sub


Private Sub lvwHistory_ItemClick(ByVal Item As MSComctlLib.ListItem)
    If Item.SmallIcon = "imgAgentRunningError" Then
        cmdError.Enabled = True
    Else
        cmdError.Enabled = False
    End If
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
