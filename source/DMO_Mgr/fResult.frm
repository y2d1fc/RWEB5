VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form fResult 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Trigger for Table"
   ClientHeight    =   3885
   ClientLeft      =   60
   ClientTop       =   300
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   5910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmd 
      Caption         =   "&Remove"
      Height          =   360
      Index           =   3
      Left            =   4440
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Save"
      Height          =   360
      Index           =   2
      Left            =   3120
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox cbo 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   0
      Width           =   2175
   End
   Begin RichTextLib.RichTextBox tRes 
      Height          =   2895
      Left            =   0
      TabIndex        =   2
      Top             =   480
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   5106
      _Version        =   393217
      ScrollBars      =   3
      TextRTF         =   $"fResult.frx":0000
   End
   Begin VB.CommandButton cmd 
      Caption         =   "C&ancel"
      Height          =   360
      Index           =   0
      Left            =   120
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&New"
      Height          =   360
      Index           =   1
      Left            =   1680
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblNewI 
      BackColor       =   &H8000000D&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   4080
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label lbl 
      Caption         =   "Selected Object:"
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   1695
   End
End
Attribute VB_Name = "fResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private iActionMode As optAction
Private bConfirm As Boolean
Private bDirty As Boolean
Private bLoaded As Boolean
Private sDBName As String
Private sStuf As String


Public Property Get Confirm() As Boolean
    Confirm = bConfirm
End Property


Private Sub cbo_Click()
    If iActionMode = act_Tri Then
        LoadTrigger cbo.List(cbo.ListIndex)
    End If
End Sub


Private Sub cmd_Click(Index As Integer)

    Select Case Index
        Case 0
            If iActionMode = act_Response Or iActionMode = act_Computed Then
                Me.Hide
            Else
                Unload Me
            End If
        Case 1  'New
            tRes.SetFocus
            If iActionMode = act_Tri Then
                If Not lblNewI.Visible Then NewTrigger
            ElseIf iActionMode = act_SP Then
MsgBox "LoadPermission                "
                'LoadPermission sDBName, sStuf, act_SP
            End If
        Case 2  'Save
            tRes.SetFocus
            If iActionMode = act_Tri Then
                If lblNewI.Visible Then SaveTrigger
            ElseIf iActionMode = act_SP Then
                If bDirty Then SaveStoredProc
            ElseIf iActionMode = act_Response Or iActionMode = act_Computed Then
                bConfirm = True
                Me.Hide
            End If
        Case 3  'delete
            tRes.SetFocus
            If iActionMode = act_Tri Then
                If lblNewI.Visible Then
                    lblNewI.Visible = False
                    tRes.Text = ""
                    tRes.Locked = True
                Else
                    If cbo.ListCount Then DelTrigger cbo.ListIndex
                End If
            End If
    End Select

End Sub


Private Sub SaveStoredProc()

Dim lErr As Long, sErr As String
Dim oSP As SQLDMO.StoredProcedure
    
    Set oSP = New SQLDMO.StoredProcedure
    
    oSP.Name = sStuf
    oSP.Text = tRes.Text
    On Local Error Resume Next
    objServer.Databases(sDBName).StoredProcedures.Add oSP
    lErr = Err.Number
    sErr = Err.Description
    On Local Error GoTo 0
    Set oSP = Nothing
    
    If lErr <> 0 Then
        MsgBox "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
    Else
        cmd(2).Visible = False
        tRes.Locked = True
        bDirty = False
    End If
    
End Sub


Private Sub SaveTrigger()

Dim lErr As Long, sErr As String
Dim oTr As SQLDMO.Trigger
    
    Set oTr = New SQLDMO.Trigger
    
    oTr.Name = lblNewI
    oTr.Text = tRes.Text
    On Local Error Resume Next
    objServer.Databases(sDBName).Tables(sStuf).Triggers.Add oTr
    lErr = Err.Number
    sErr = Err.Description
    On Local Error GoTo 0
    Set oTr = Nothing
    
    If lErr <> 0 Then
        MsgBox "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
    Else
        cbo.AddItem lblNewI
        lblNewI.Visible = False
        cbo.ListIndex = cbo.ListCount - 1
    End If
    
End Sub


Private Sub DelTrigger(ByVal iItem As Integer)

Dim lErr As Long, sErr As String
    
    On Local Error Resume Next
    objServer.Databases(sDBName).Tables(sStuf).Triggers.Remove cbo.Text
    lErr = Err.Number
    sErr = Err.Description
    On Local Error GoTo 0
    
    If lErr = 0 Then
        cbo.RemoveItem iItem
        tRes.Text = ""
        If cbo.ListCount Then cbo.ListIndex = 0
    Else
        MsgBox "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
    End If
    
End Sub


Private Sub NewTrigger()

Dim bConfirm As Boolean
Dim sBuf As String
    
    Screen.MousePointer = vbDefault
    fPwd.Action() = act_Tbl
    
    'fPwd.Caption = ZLoadResString(103 + mgMulti) & " Trigger ..."
    fPwd.Caption = "New Trigger ..."
    fPwd.Stuff() = "Trigger"
    fPwd.Show vbModal, Me
    bConfirm = fPwd.Confirm()
    If bConfirm Then sBuf = fPwd.Stuff()
    Unload fPwd
        
    If bConfirm Then
        lblNewI.Visible = True
        lblNewI = sBuf
        tRes.Text = "CREATE TRIGGER [" & sBuf & "]" & vbLf & "ON dbo." & sStuf & vbLf & String$(2, vbTab) & "FOR DELETE, INSERT, UPDATE" & vbLf & String$(2, vbTab) & "AS"
        tRes.Locked = False
    End If

End Sub


Private Sub Form_Load()
    'CenterForm Me
End Sub


Private Sub Form_Resize()
Static b As Boolean
    
    If Not b Then
        b = True
        On Error Resume Next
        If Me.Width < 6030 Then Me.Width = 6030
        If Me.Height < 4245 Then Me.Height = 4245
        SizeControls
        b = False
    End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Set fResult = Nothing
End Sub


Private Sub SizeControls()

Dim i As Integer
    
    cmd(0).Top = Me.ScaleHeight - (cmd(0).Height + 50)
    
    For i = 1 To 3
        cmd(i).Top = cmd(0).Top
        cmd(i).Left = cmd(0).Left + i * (cmd(0).Width + 25)
    Next
        
    If iActionMode = act_Null Or iActionMode = act_SP Then
        tRes.Top = 25
        tRes.Height = cmd(0).Top - 50
    Else
        tRes.Top = cbo.Top + cbo.Height + 25
        tRes.Height = cmd(0).Top - 50 - (cbo.Top + cbo.Height + 50)
    End If
    tRes.Width = Me.ScaleWidth - (2 * tRes.Left)
        
End Sub


Public Property Let Action(ByVal i As optAction)
    
    iActionMode = i
    Select Case iActionMode
        Case act_Null, act_Response  'Result
            lbl.Visible = False
            lblNewI.Visible = False
            cbo.Visible = False
            bLoaded = True
            tRes.Locked = True
            If i = act_Response Then
                cmd(2).Caption = "&Ok"
                cmd(2).Visible = True
                cmd(2).Default = True
            End If
        Case act_Computed
            lbl.Visible = False
            lblNewI.Visible = False
            cbo.Visible = False
            bLoaded = True
            cmd(2).Caption = "&Ok"
            cmd(2).Visible = True
        Case act_SP
            lbl.Visible = False
            lblNewI.Visible = False
            cbo.Visible = False
            cmd(1).Visible = False
            cmd(2).Visible = True
            cmd(3).Visible = False
            tRes.Locked = False
            bDirty = True
        Case act_Tri
            Debug.Print cmd(1).Caption
            cmd(1).Visible = True
            cmd(2).Visible = True
            cmd(3).Visible = True
    End Select
    
End Property


Public Sub Stuff_SP(ByVal sDB As String, ByVal sSP As String)
    sDBName = sDB
    sStuf = sSP
End Sub


Public Sub Stuff_Trigger(ByVal sDB As String, ByVal sTb As String)
    
Dim i As Integer
Dim oTbl As SQLDMO.Table
    
    sDBName = sDB
    sStuf = sTb
    
    
    Set oTbl = objServer.Databases(sDBName).Tables(sStuf)
        
    For i = 1 To oTbl.Triggers.Count
        cbo.AddItem oTbl.Triggers(i).Name
    Next
    Set oTbl = Nothing
    If cbo.ListCount Then
        cbo.ListIndex = 0
    Else
        tRes.Locked = True
    End If
    
End Sub


Private Sub LoadTrigger(ByVal sName As String)

Dim oTr As SQLDMO.Trigger
        
    Set oTr = objServer.Databases(sDBName).Tables(sStuf).Triggers(sName)
    tRes.Text = oTr.Text
    Set oTr = Nothing
    tRes.Locked = True
    
End Sub
