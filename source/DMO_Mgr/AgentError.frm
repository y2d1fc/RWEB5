VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AgentError 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Error Details of the XXXX Agent"
   ClientHeight    =   5145
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7995
   Icon            =   "AgentError.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   7995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtLastCommand 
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
      Height          =   495
      Left            =   1320
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Top             =   1320
      Width           =   6525
   End
   Begin VB.TextBox txtLastAction 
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
      Height          =   495
      Left            =   1320
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   9
      Top             =   780
      Width           =   6525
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
      Height          =   315
      Left            =   5250
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   420
      Width           =   2595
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
      Height          =   315
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   420
      Width           =   2595
   End
   Begin VB.TextBox txtAgent 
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
      Height          =   315
      Left            =   5250
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   60
      Width           =   2595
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
      Height          =   315
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   60
      Width           =   2595
   End
   Begin VB.Frame fraError 
      Caption         =   "Error information"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2505
      Left            =   150
      TabIndex        =   12
      Top             =   1920
      Width           =   7695
      Begin VB.TextBox txtErrorMessage 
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
         Height          =   495
         Left            =   1260
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Top             =   1620
         Width           =   6285
      End
      Begin MSComctlLib.ListView lvwHistory 
         Height          =   1230
         Left            =   150
         TabIndex        =   13
         Top             =   300
         Width           =   7395
         _ExtentX        =   13044
         _ExtentY        =   2170
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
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
      Begin VB.Label Label1 
         Caption         =   "&Full error message:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   210
         TabIndex        =   14
         Top             =   1650
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdOK 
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
      Left            =   6630
      TabIndex        =   16
      Top             =   4620
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Last &command:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   150
      TabIndex        =   10
      Top             =   1380
      Width           =   1065
   End
   Begin VB.Label Label6 
      Caption         =   "&Last action:"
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
      Left            =   150
      TabIndex        =   8
      Top             =   840
      Width           =   1125
   End
   Begin VB.Label Label5 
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
      Height          =   285
      Left            =   4080
      TabIndex        =   6
      Top             =   480
      Width           =   1125
   End
   Begin VB.Label Label4 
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
      Height          =   285
      Left            =   150
      TabIndex        =   2
      Top             =   480
      Width           =   1125
   End
   Begin VB.Label Label3 
      Caption         =   "&Agent name:"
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
      Left            =   4080
      TabIndex        =   4
      Top             =   120
      Width           =   1125
   End
   Begin VB.Label Label2 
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
      Height          =   285
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   1125
   End
End
Attribute VB_Name = "AgentError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public sPublisher As String
Public sAgentName As String
Public sPublication As String
Public sSubscription As String
Public sLastAction As String
Public lError As Long

Private lPixelFactorX As Long
Private lPixelFactorY As Long

Private bMerge As Boolean
Private bSnapshot As Boolean


Public Sub ShowSnapshotAgentError()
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

Dim lSourceTypeId As Long
Dim sSourceTypeId As String

    bMerge = True
    bSnapshot = False
    
    Me.Caption = "Error Details of the Snapshot Agent"
    
    txtPublisher.Text = sPublisher
    txtPublication.Text = sPublication
    txtAgent.Text = sAgentName
    'txtSubscription.Text = sSubscription
    txtSubscription.Visible = False
    txtSubscription.Enabled = False
    Label5.Visible = False
    Label5.Enabled = False
    
    txtLastAction.Text = sLastAction
    
'    txtSubscription.Visible = True
'    lblSubscription.Visible = True
    
    With lvwHistory
        '.Icons = imlAgent
        '.SmallIcons = imlAgent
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
        
        Set objColHeader = .ColumnHeaders.Add(, , "Category", 1305, lvwColumnLeft)  'objColHeader.Width = ListView1.Width / 2
        .ColumnHeaders.Add , , "Source", 3479 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Number", 2115
        'Set objColHeader = .ColumnHeaders.Add(, , "Error", 0)
        
        'Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumMergeAgentSessionDetails(sAgentName, sSessionID)
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumAgentErrorRecords(lError) '(7).GetColumnString(2, 6)
        
        For lRows = 1 To objQueryResults.Rows
            lSourceTypeId = objQueryResults.GetColumnLong(lRows, 1)
            
            If lSourceTypeId = 5 Then
                sSourceTypeId = "Data Source"
            Else
                sSourceTypeId = lSourceTypeId
            End If
            
            If lSourceTypeId = 1 Then
                txtLastCommand = objQueryResults.GetColumnString(lRows, 4)
                Label7.Enabled = True
            Else
                Set objListItem = .ListItems.Add(, , sSourceTypeId)
                
                'objListItem.SmallIcon = "imgSubsAgentNotRunning"
                Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
                Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
                'Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
                objListSubItem.Tag = objQueryResults.GetColumnString(lRows, 4)
            End If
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
End Sub


Public Sub ShowMergeAgentError()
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

Dim lSourceTypeId As Long
Dim sSourceTypeId As String

    bMerge = True
    bSnapshot = False
    
    Me.Caption = "Error Details of the Merge Agent"
    
    txtPublisher.Text = sPublisher
    txtPublication.Text = sPublication
    txtAgent.Text = sAgentName
    txtSubscription.Text = sSubscription
    txtSubscription.Visible = True
    txtSubscription.Enabled = True
    Label5.Visible = True
    Label5.Enabled = True
    
    txtLastAction.Text = sLastAction
    
'    txtSubscription.Visible = True
'    lblSubscription.Visible = True
    
    With lvwHistory
        '.Icons = imlAgent
        '.SmallIcons = imlAgent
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
        
        Set objColHeader = .ColumnHeaders.Add(, , "Category", 1305, lvwColumnLeft)  'objColHeader.Width = ListView1.Width / 2
        .ColumnHeaders.Add , , "Source", 3479 ', , lvwColumnLeft, "imgTable"
        .ColumnHeaders.Add , , "Number", 2115
        'Set objColHeader = .ColumnHeaders.Add(, , "Error", 0)
        
        'Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumMergeAgentSessionDetails(sAgentName, sSessionID)
        Set objQueryResults = objServer.Replication.Distributor.DistributionPublishers(sPublisher).EnumAgentErrorRecords(lError)  '(7).GetColumnString(2, 6)
        
        For lRows = 1 To objQueryResults.Rows
            lSourceTypeId = objQueryResults.GetColumnLong(lRows, 1)
            
            If lSourceTypeId = 5 Then
                sSourceTypeId = "Data Source"
            Else
                sSourceTypeId = lSourceTypeId
            End If
            
            If lSourceTypeId = 1 Then
                txtLastCommand = objQueryResults.GetColumnString(lRows, 4)
                Label7.Enabled = True
            Else
                Set objListItem = .ListItems.Add(, , sSourceTypeId)
                
                'objListItem.SmallIcon = "imgSubsAgentNotRunning"
                Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 2))
                Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 3))
                'Set objListSubItem = objListItem.ListSubItems.Add(, , objQueryResults.GetColumnString(lRows, 4))
                objListSubItem.Tag = objQueryResults.GetColumnString(lRows, 4)
            End If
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

    
End Sub


Private Sub cmdOK_Click()
    Unload Me
End Sub


Private Sub Form_Activate()
    lvwHistory.SetFocus
End Sub


Private Sub Form_Load()
    Label7.Enabled = False
End Sub


Private Sub lvwHistory_ItemClick(ByVal Item As MSComctlLib.ListItem)
    txtErrorMessage = Item.ListSubItems(2).Tag
End Sub


Private Sub txtAgent_GotFocus()
    txtAgent.SelStart = 0
    txtAgent.SelLength = Len(txtAgent.Text)
End Sub


Private Sub txtErrorMessage_GotFocus()
    txtErrorMessage.SelStart = 0
    txtErrorMessage.SelLength = Len(txtErrorMessage.Text)
End Sub


Private Sub txtLastAction_GotFocus()
    txtLastAction.SelStart = 0
    txtLastAction.SelLength = Len(txtLastAction.Text)
End Sub


Private Sub txtLastCommand_GotFocus()
    txtLastCommand.SelStart = 0
    txtLastCommand.SelLength = Len(txtLastCommand.Text)
End Sub


Private Sub txtPublication_GotFocus()
    txtPublication.SelStart = 0
    txtPublication.SelLength = Len(txtPublication.Text)
End Sub


Private Sub txtPublisher_GotFocus()
    txtPublisher.SelStart = 0
    txtPublisher.SelLength = Len(txtPublisher.Text)
End Sub


Private Sub txtSubscription_GotFocus()
    txtSubscription.SelStart = 0
    txtSubscription.SelLength = Len(txtSubscription.Text)
End Sub
