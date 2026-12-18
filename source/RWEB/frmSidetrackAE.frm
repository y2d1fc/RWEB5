VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSidetrackAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sidetrack Add / Edit"
   ClientHeight    =   5685
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6285
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSidetrackAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5685
   ScaleWidth      =   6285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraSidetrack 
      Caption         =   "Sidetrack Information"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   150
      TabIndex        =   0
      Top             =   90
      Width           =   6015
      Begin VB.TextBox txtUWI 
         Height          =   315
         Left            =   2790
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1410
         Width           =   2625
      End
      Begin VB.ComboBox cboParentHole 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   2625
      End
      Begin VB.TextBox txtSidetrackNumber 
         Height          =   315
         Left            =   2790
         MaxLength       =   50
         TabIndex        =   5
         Top             =   630
         Width           =   2625
      End
      Begin VB.ComboBox cboHoleType 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1020
         Width           =   2625
      End
      Begin VB.TextBox txtKickOffMD 
         Height          =   315
         Left            =   2790
         TabIndex        =   12
         Top             =   1800
         Width           =   1695
      End
      Begin VB.TextBox txtKickOffTVD 
         Height          =   315
         Left            =   2790
         TabIndex        =   14
         Top             =   2190
         Width           =   1695
      End
      Begin VB.TextBox txtDrillerMD 
         Height          =   315
         Left            =   2790
         TabIndex        =   19
         Top             =   2970
         Width           =   1695
      End
      Begin VB.TextBox txtTDLoggerMD 
         Height          =   315
         Left            =   2790
         TabIndex        =   26
         Top             =   4140
         Width           =   1695
      End
      Begin VB.TextBox txtDrillerTVD 
         Height          =   315
         Left            =   2790
         TabIndex        =   21
         Top             =   3360
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtpKickOffDate 
         Height          =   315
         Left            =   2790
         TabIndex        =   17
         Top             =   2580
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-mmm-yyyy"
         Format          =   54919171
         CurrentDate     =   37027
      End
      Begin MSComCtl2.DTPicker dtpTotalDepthDate 
         Height          =   315
         Left            =   2790
         TabIndex        =   24
         Top             =   3750
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-mmm-yyyy"
         Format          =   54919171
         CurrentDate     =   37027
      End
      Begin MSComctlLib.Toolbar tbrInterpolateKickOff 
         Height          =   390
         Left            =   4560
         TabIndex        =   15
         Top             =   2160
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar tbrInterpolateDrillerTD 
         Height          =   390
         Left            =   4560
         TabIndex        =   22
         Top             =   3330
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Label lblUWI 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "UWI"
         Height          =   195
         Left            =   2115
         TabIndex        =   8
         Top             =   1470
         Width           =   315
      End
      Begin VB.Label lblParentHole 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Parent Hole"
         Height          =   195
         Left            =   150
         TabIndex        =   1
         Top             =   300
         Width           =   2280
      End
      Begin VB.Label lblSidetrack 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Sidetrack #"
         Height          =   195
         Left            =   150
         TabIndex        =   3
         Top             =   690
         Width           =   2280
      End
      Begin VB.Label lblHoleType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hole Type"
         Height          =   195
         Left            =   150
         TabIndex        =   6
         Top             =   1080
         Width           =   2280
      End
      Begin VB.Label lblKickOffMD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Kick Off Depth (x MDRT)"
         Height          =   195
         Left            =   150
         TabIndex        =   10
         Top             =   1860
         Width           =   2280
      End
      Begin VB.Label lblKickOffTVD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Kick Off Depth (x TVDRT)"
         Height          =   195
         Left            =   150
         TabIndex        =   13
         Top             =   2250
         Width           =   2280
      End
      Begin VB.Label lblKickOffDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Kick Off Date Time"
         Height          =   195
         Left            =   150
         TabIndex        =   16
         Top             =   2640
         Width           =   2280
      End
      Begin VB.Label lblTDDrillerMD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "TD Driller (x MDRT)"
         Height          =   195
         Left            =   150
         TabIndex        =   18
         Top             =   3030
         Width           =   2280
      End
      Begin VB.Label lblTDDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total Depth Date Time"
         Height          =   195
         Left            =   150
         TabIndex        =   23
         Top             =   3810
         Width           =   2280
      End
      Begin VB.Label lblTDLoggerMD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "TD Logger (x MDRT)"
         Height          =   195
         Left            =   150
         TabIndex        =   25
         Top             =   4200
         Width           =   2280
      End
      Begin VB.Label lblTDDrillerTVD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "TD Driller (x TVDRT)"
         Height          =   195
         Left            =   150
         TabIndex        =   20
         Top             =   3420
         Width           =   2280
      End
      Begin VB.Label lblRequiredAster 
         Alignment       =   2  'Center
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Index           =   0
         Left            =   5400
         TabIndex        =   4
         ToolTipText     =   "Sidetrack # is a required entry"
         Top             =   660
         Width           =   270
      End
      Begin VB.Label lblRequiredAster 
         Alignment       =   2  'Center
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Index           =   1
         Left            =   4470
         TabIndex        =   11
         ToolTipText     =   "Kick Off Depth (MD) is a required entry"
         Top             =   1830
         Width           =   270
      End
   End
   Begin VB.PictureBox picRequiredFieldText 
      Enabled         =   0   'False
      Height          =   375
      Left            =   810
      ScaleHeight     =   315
      ScaleWidth      =   2565
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   4680
      Width           =   2625
      Begin VB.Label lblRequiredText 
         AutoSize        =   -1  'True
         Caption         =   " indicates a required field"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   360
         TabIndex        =   31
         ToolTipText     =   "Kick Off Depth (MD) is a required entry"
         Top             =   0
         Width           =   1800
      End
      Begin VB.Label lblRequiredTextAster 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   60
         TabIndex        =   30
         ToolTipText     =   "Kick Off Depth (MD) is a required entry"
         Top             =   0
         Width           =   150
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Add"
      Default         =   -1  'True
      Height          =   375
      Left            =   2370
      TabIndex        =   27
      Top             =   5070
      Width           =   1215
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      CausesValidation=   0   'False
      Height          =   375
      Left            =   3810
      TabIndex        =   28
      Top             =   5070
      Width           =   1215
   End
End
Attribute VB_Name = "frmSidetrackAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public DialogResult As Boolean
Private sValidErrMsg As String
Private colHoleTypes As Collection
Private colParentHoles As Collection

Public InitialHoleType As String
Public InitialParentHole As String

Public Function HoleType() As String
   HoleType = colHoleTypes(cboHoleType.ListIndex + 1)
End Function
Public Function ParentHole() As String
   ParentHole = colParentHoles(cboParentHole.ListIndex + 1)
End Function

Private Sub btnCancel_Click()
    DialogResult = False
    Me.Hide
End Sub

Private Function ValidateSidetrack() As Boolean
Dim i As Integer
Dim IsValid As Boolean

   sValidErrMsg = ""
   'If CancelValidate Then Exit Sub
  
   IsValid = True
  
'  If rsSideTrack.RecordCount = 0 Then Exit Sub
  
  
   'Check mandatory columns:-
   If Len(Trim$(txtSidetrackNumber.Text)) = 0 Then
      IsValid = False
      sValidErrMsg = "SideTrack #" & VMANDATORY
      Call MoveToTextBox(txtSidetrackNumber)
   ElseIf Not (Len(txtKickOffMD.Text) > 0) Then
      IsValid = False
      sValidErrMsg = "Kick Off Depth (MD)" & VMANDATORY
      Call MoveToTextBox(txtKickOffMD)
  
   ' Double fields contain numeric info only
   ElseIf Not (IsValidDouble(txtKickOffMD.Text)) Then
      IsValid = False
      sValidErrMsg = "Kick Off Depth (MD)" & VNOTDOUBLE
      Call MoveToTextBox(txtKickOffMD)
   ElseIf Not (IsValidDouble(txtKickOffTVD.Text)) Then
      IsValid = False
      sValidErrMsg = "Kick Off Depth (TVD)" & VNOTDOUBLE
      Call MoveToTextBox(txtKickOffTVD)
   
   ElseIf Not (IsValidDouble(txtDrillerMD.Text)) Then
      IsValid = False
      sValidErrMsg = "Total Depth Driller (MD)" & VNOTDOUBLE
      Call MoveToTextBox(txtDrillerMD)
   ElseIf Not (IsValidDouble(txtDrillerTVD.Text)) Then
      IsValid = False
      sValidErrMsg = "Total Depth Driller (TVD)" & VNOTDOUBLE
      Call MoveToTextBox(txtDrillerTVD)
   ElseIf Not (IsValidDouble(txtTDLoggerMD.Text)) Then
      IsValid = False
      sValidErrMsg = "Total Depth Logger (TVD)" & VNOTDOUBLE
      Call MoveToTextBox(txtTDLoggerMD)
   End If
  
   'check parent hole kick-off depth is above this sidetrack kick-off
   For i = 1 To UBound(ParentHoles, 2)
      If ParentHoles(3, i) = colParentHoles(cboParentHole.ListIndex + 1) Then
         
         If val(txtKickOffMD.Text) < ParentHoles(2, i) Then
            IsValid = False
            sValidErrMsg = "Kick-Off Depth must be below Parent-Hole Kick-Off."
            Call MoveToTextBox(txtKickOffMD)
            GoTo exit_function
         End If
         
         If Not IsNull(ParentHoles(4, i)) Then
            If val(txtKickOffMD.Text) > ParentHoles(4, i) Then
               IsValid = False
               sValidErrMsg = "Kick-Off Depth must be above Parent-Hole TD."
               Call MoveToTextBox(txtKickOffMD)
               GoTo exit_function
            End If
         End If
         Exit For
      End If
   Next
  
exit_function:
   ValidateSidetrack = IsValid
End Function

Private Sub btnOK_Click()
   If ValidateSidetrack Then
      DialogResult = True
      Me.Hide
   Else
      MsgBox (VERRORMSG & sValidErrMsg)
   End If
End Sub


Private Sub dtpKickOffDate_Change()
   dtpKickOffDate.DataChanged = True
End Sub


Private Sub dtpTotalDepthDate_Change()
   dtpTotalDepthDate.DataChanged = True
End Sub

Private Sub Form_Load()
   On Error GoTo err_handler
   
   DialogResult = False
   FontFormControls Me
   
   dtpKickOffDate.Format = dtpCustom
   dtpKickOffDate.CustomFormat = "dd-MMM-yyyy HH:mm" ' tt"
   dtpTotalDepthDate.Format = dtpCustom
   dtpTotalDepthDate.CustomFormat = "dd-MMM-yyyy HH:mm" ' tt"
   
   LoadParentHoleSelection
   LoadHoleTypes
   ShowUOMTitles

   On Error Resume Next
   tbrInterpolateKickOff.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateKickOff.Buttons(1).Image = 1

   tbrInterpolateDrillerTD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateDrillerTD.Buttons(1).Image = 1

   On Error Resume Next
   lblRequiredAster(0).Font.Name = "Verdana"
   lblRequiredAster(1).Font.Name = "Verdana"
   lblRequiredTextAster.Font.Name = "Verdana"
exit_sub:
   'Security
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub Form_Resize()
Dim dblButtonPanelWidth As Double

   dblButtonPanelWidth = btnOK.Width + (Screen.TwipsPerPixelX * 8) + btnCancel.Width
   
   btnOK.Left = (Me.ScaleWidth / 2) - (dblButtonPanelWidth / 2)
   btnOK.Top = Me.ScaleHeight - btnOK.Height - (Screen.TwipsPerPixelY * 6)
   
   btnCancel.Left = btnOK.Left + btnOK.Width + (Screen.TwipsPerPixelX * 8)
   btnCancel.Top = btnOK.Top
   
   picRequiredFieldText.BorderStyle = 0
   lblRequiredTextAster.Move 0, 0
   lblRequiredText.Move lblRequiredTextAster.Width, 0
   lblRequiredText.AutoSize = True
   picRequiredFieldText.Width = lblRequiredText.Left + lblRequiredText.Width + (Screen.TwipsPerPixelX * 4) * picRequiredFieldText.BorderStyle
   picRequiredFieldText.Height = lblRequiredText.Height + (Screen.TwipsPerPixelY * 4) * picRequiredFieldText.BorderStyle
   picRequiredFieldText.Move (Me.ScaleWidth / 2) - (picRequiredFieldText.Width / 2), btnOK.Top - picRequiredFieldText.Height - (Screen.TwipsPerPixelY * 12)
End Sub

Public Sub ShowUOMTitles()
Dim cu As UOM
Dim sCap As String

   Set cu = New UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit

   'kick off depth
   sCap = lblKickOffMD.Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label("tblSideTrack", "ko_depth"))
   lblKickOffMD.Caption = sCap
    
   'kick off depth TVD
   sCap = lblKickOffTVD.Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label("tblSideTrack", "ko_tvd"))
   lblKickOffTVD.Caption = sCap
          
   'TD Driller
   sCap = lblTDDrillerMD.Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label("tblSideTrack", "td_drillermd"))
   lblTDDrillerMD.Caption = sCap
    
   'TD TVD Driller
   sCap = lblTDDrillerTVD.Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label("tblSideTrack", "td_drillertvdrt"))
   lblTDDrillerTVD.Caption = sCap
    
   'TD Logger
   sCap = lblTDLoggerMD.Caption
   sCap = Replace(sCap, "(x", "(" & cu.Label("tblSideTrack", "td_loggermd"))
   lblTDLoggerMD.Caption = sCap
    
   

   ReleaseObject cu
End Sub

Public Sub InitialiseAdd()
   Me.Caption = "Add Sidetrack"
   btnOK.Caption = "Add"
   btnCancel.Visible = True
   
   'Initial data
   dtpKickOffDate.value = Now
   dtpKickOffDate.value = Null

   dtpTotalDepthDate.value = Now
   dtpTotalDepthDate.value = Null

    
   ControlsChanged Me, True
End Sub

Public Sub InitialiseEdit()
   If bWriteOK And modMain.blnWriteWellMaint Then
      Me.Caption = "Edit Sidetrack"
   Else
      Me.Caption = "View Sidetrack"
   End If
   
   btnOK.Caption = "OK"
   btnCancel.Visible = True
   ControlsChanged Me, False
End Sub

Private Sub LoadParentHoleSelection()
Dim rs As ADODB.Recordset
Dim sSql As String
   
   On Error GoTo err_handler
   
   cboParentHole.Clear
   Set colParentHoles = New Collection
   
   sSql = "SELECT HoleID, Sidetrack, WellType "
   sSql = sSql & " FROM tblSideTrack "
   sSql = sSql & " WHERE WellID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " ORDER BY WellType"
      
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
      
   'Main hole
   rs.Filter = "SideTrack=0"
   If Not rs.EOF Then
      If Not IsNull(rs.fields("WellType").value) Then
         cboParentHole.AddItem rs.fields("WellType").value
      Else
         cboParentHole.AddItem "<unnamed main>"
      End If
      colParentHoles.Add rs.fields("HoleId").value
      
      If InitialParentHole = "" Then
         If rs.fields("HoleId").value = Current.Well.HoleID Then
            cboParentHole.ListIndex = cboParentHole.NewIndex
         End If
      Else
         If rs.fields("HoleId").value = InitialParentHole Then
            cboParentHole.ListIndex = cboParentHole.NewIndex
         End If
      End If
      rs.MoveNext
   End If
   
   'Other holes
   rs.Filter = "SideTrack<>0" '=1"
   Do While Not rs.EOF
      If Not IsNull(rs.fields("WellType").value) Then
         cboParentHole.AddItem rs.fields("WellType").value
      Else
         cboParentHole.AddItem "<unnamed sidetrack>"
      End If
      colParentHoles.Add rs.fields("HoleId").value
      
      If InitialParentHole = "" Then
         If rs.fields("HoleId").value = Current.Well.HoleID Then
            cboParentHole.ListIndex = cboParentHole.NewIndex
         End If
      Else
         If rs.fields("HoleId").value = InitialParentHole Then
            cboParentHole.ListIndex = cboParentHole.NewIndex
         End If
      End If
      
      rs.MoveNext
   Loop
   
   If cboParentHole.ListIndex = -1 Then
      cboParentHole.ListIndex = 0
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub

Private Sub LoadHoleTypes()
Dim rs As ADODB.Recordset
Dim sSql As String

   On Error GoTo err_handler

   cboHoleType.Clear
   Set colHoleTypes = New Collection
      
   sSql = "SELECT WellClassID, Class_Name "
   sSql = sSql & " FROM LU_Well_Classification WHERE Class_Type = " & SqlChar("H")
   sSql = sSql & " ORDER BY Class_Name"
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
    
   Do While Not rs.EOF
      cboHoleType.AddItem rs.fields("Class_Name").value
      colHoleTypes.Add rs.fields("WellClassID").value
      
      If InitialHoleType = "" Then
         If rs.fields("Class_Name").value = "Sidetrack" Then
            cboHoleType.ListIndex = cboHoleType.NewIndex
         End If
      Else
         If rs.fields("WellClassID").value = InitialHoleType Then
            cboHoleType.ListIndex = cboHoleType.NewIndex
         End If
      End If
      rs.MoveNext
   Loop
   
   If cboHoleType.ListIndex = -1 Then
      cboHoleType.ListIndex = 0
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
   Resume exit_sub
   Resume
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set colHoleTypes = Nothing
   Set colParentHoles = Nothing
End Sub

Private Sub tbrInterpolateDrillerTD_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
'Dim dblRigRT As Double
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtDrillerMD.Text) Then
      GoTo exit_sub
   End If
   
   'If IsNumeric(txtGeo(9).Text) Then
   '   dblRigRT = Val(txtGeo(9).Text)
   'End If
   
   dblMD = txtDrillerMD.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtDrillerTVD.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00") ' - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolateKickOff_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
'Dim dblRigRT As Double
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtKickOffMD.Text) Then
      GoTo exit_sub
   End If
   
   'If IsNumeric(txtGeo(9).Text) Then
   '   dblRigRT = Val(txtGeo(9).Text)
   'End If
   
   dblMD = txtKickOffMD.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtKickOffTVD.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00") ' - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub
