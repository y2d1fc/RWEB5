VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmIntervalAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Interval"
   ClientHeight    =   7170
   ClientLeft      =   405
   ClientTop       =   975
   ClientWidth     =   10935
   ControlBox      =   0   'False
   HelpContextID   =   52
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7170
   ScaleWidth      =   10935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame frameInterval 
      Caption         =   "Selected Interval"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6495
      Left            =   120
      TabIndex        =   24
      Top             =   90
      Width           =   10725
      Begin VB.TextBox txtInt 
         DataField       =   "Bottom Depth"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   9
         Left            =   4920
         TabIndex        =   8
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtInt 
         DataField       =   "Top Depth"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   8
         Left            =   4920
         TabIndex        =   3
         Top             =   360
         Width           =   1215
      End
      Begin VB.CommandButton btnAutuQry 
         Caption         =   "&Query"
         Height          =   375
         Left            =   9720
         TabIndex        =   16
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtInt 
         DataField       =   "Top Depth"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   1
         Left            =   2100
         TabIndex        =   1
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txtInt 
         DataField       =   "Bottom Depth"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   2
         Left            =   2100
         TabIndex        =   6
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtInt 
         DataField       =   "ROP Min"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   3
         Left            =   8400
         TabIndex        =   11
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txtInt 
         DataField       =   "ROP Max"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   4
         Left            =   8400
         TabIndex        =   13
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtInt 
         DataField       =   "ROP Average"
         DataSource      =   "dsInterval"
         Height          =   315
         Index           =   5
         Left            =   8400
         TabIndex        =   15
         Top             =   1080
         Width           =   1215
      End
      Begin VB.CommandButton btnAddSample 
         Caption         =   "&Add Sample.."
         Height          =   375
         Left            =   9120
         TabIndex        =   19
         Top             =   4800
         Width           =   1455
      End
      Begin VB.Frame Frame4 
         Caption         =   "Descriptions"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3252
         Left            =   120
         TabIndex        =   17
         Top             =   1440
         Width           =   10485
         Begin VB.TextBox txtInt 
            DataField       =   "Descriptions"
            DataSource      =   "dsInterval"
            Height          =   2892
            Index           =   6
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   18
            Top             =   240
            Width           =   9945
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Comments"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1212
         Left            =   120
         TabIndex        =   20
         Top             =   5160
         Width           =   10485
         Begin VB.TextBox txtInt 
            DataField       =   "Comments"
            DataSource      =   "dsInterval"
            Height          =   852
            Index           =   7
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            Top             =   240
            Width           =   9945
         End
      End
      Begin MSComctlLib.Toolbar tbrInterpolateTopTVD 
         Height          =   390
         Left            =   6150
         TabIndex        =   4
         Top             =   330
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
      Begin MSComctlLib.Toolbar tbrInterpolateBottomTVD 
         Height          =   390
         Left            =   6150
         TabIndex        =   9
         Top             =   690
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "(x TVDSS)"
         Height          =   255
         Index           =   9
         Left            =   3750
         TabIndex        =   7
         Top             =   780
         Width           =   1125
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "(x TVDSS)"
         Height          =   255
         Index           =   8
         Left            =   3750
         TabIndex        =   2
         Top             =   420
         Width           =   1125
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Top (x MDRT)"
         Height          =   255
         Index           =   1
         Left            =   30
         TabIndex        =   0
         Top             =   420
         Width           =   2025
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Bottom (x MDRT)"
         Height          =   255
         Index           =   2
         Left            =   30
         TabIndex        =   5
         Top             =   780
         Width           =   2025
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Minimum (x)"
         Height          =   255
         Index           =   3
         Left            =   6660
         TabIndex        =   10
         Top             =   420
         Width           =   1665
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Maximum (x)"
         Height          =   255
         Index           =   4
         Left            =   6660
         TabIndex        =   12
         Top             =   780
         Width           =   1665
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "ROP Average (x)"
         Height          =   255
         Index           =   5
         Left            =   6660
         TabIndex        =   14
         Top             =   1140
         Width           =   1665
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   5640
      TabIndex        =   23
      Top             =   6690
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   4320
      TabIndex        =   22
      Top             =   6690
      Width           =   1095
   End
End
Attribute VB_Name = "frmIntervalAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       If condition base on setting

Public dDate As Date
Private cu As PDSIUOM.UOM
Public Retval As Integer

Private lOldButtonLeft As Long
Private dblRigRT As Double

Private Sub GetRigRT()
Dim rs As ADODB.Recordset
Dim sSql As String

   Set cu = New PDSIUOM.UOM
   cu.Load cnRweb.connectionString, Cur_DisplayUnit
   
   dblRigRT = 0
   
   sSql = "SELECT Rig_RT_Above_datum "  'Northing,Easting,
   sSql = sSql & " FROM Well_Table "
   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
   ReleaseObject rs
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      If Not IsNull(rs.fields("Rig_RT_Above_datum").value) Then
         dblRigRT = cu.getX("Well_Table", "Rig_RT_Above_datum", rs.fields("Rig_RT_Above_datum").value)
      End If
   End If
   
   ReleaseObject rs
End Sub

Public Sub Initialise()
    
   GetRigRT

End Sub

Public Sub InitialiseAdd()
    On Error Resume Next
    Initialise
    
    frmIntervalAE.Caption = "Add Interval"
    btnOK.Caption = "Add"
    btnCancel.Visible = True
    'lOldButtonLeft = btnOK.left
    ControlsChanged Me, True

End Sub
Public Sub InitialiseEdit()
On Error Resume Next
    Initialise
    
   If bWriteOK Then
      frmIntervalAE.Caption = "Edit Interval"
   Else
      frmIntervalAE.Caption = "View Interval"
   End If
   
   btnOK.Caption = "OK"
   btnCancel.Visible = True
   ControlsChanged Me, False
    'lOldButtonLeft = btnOK.left
    'btnOK.left = (frmIntervalAE.width - btnOK.width) / 2

'   LockFormControls Me
'   btnCancel.Enabled = True
   
End Sub

Private Sub btnAddSample_Click()
On Error Resume Next
    Dim sString As String
    Dim sOld As String
    Dim i As Integer
    
    If Not ValidateInterval Then Exit Sub
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Cuttings Descriptions form...")
    sString = ""
    frmMorning.sReportText = ""
    
    CuttingsHeader_bEdit = False     ' Used by Sub Initialise, which is now
    CuttingsHeader_bShows = False    ' called by frmCuttingsHeader.Form_Load
                                     ' This change is to allow tdbgrid to initialise
                                     ' properly in unbound extended mode.
    
  ' Set up the screen
    Screen.MousePointer = vbHourglass
    Load frmCuttingsHeader
    If frmCuttingsHeader.Retval = vbCancel Then
      Unload frmCuttingsHeader
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
    Else
 '    Call frmCuttingsHeader.Initialise(False, False)  ## see comment above
        Screen.MousePointer = vbDefault
        ShowStatus ("Ready")
        frmCuttingsHeader.Show vbModal
    End If
    
    sString = sString & frmMorning.sReportText
    
    i = txtInt(6).SelStart
    sOld = txtInt(6).Text
    txtInt(6).Text = Left$(sOld, i) & _
                     sString & _
                     Mid$(sOld, i + 1, Len(sOld))

 
End Sub


Private Sub btnAutuQry_Click()
   'AutoQuery
   '==========
   
   Dim sValidate As String
Dim i As Long
Dim sNAmes As Variant
Dim sTopDepth As Single
Dim sBottomDepth As Single
Dim rs As ADODB.Recordset
Dim sSql As String

   On Error Resume Next
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
   sNAmes = Array("Depth In", "Depth Out")
   
   sValidate = ""
   
   ' Fields 0-1 are mandatory
   For i = 1 To 2
      If Not (Len(txtInt(i).Text) > 0) Then
         'tabGas.Tab = 0
         sValidate = sNAmes(i) & VMANDATORY
         Call MoveToTextBox(txtInt(i))
         GoTo ValidationError
      End If
   Next i
   
   ' Fields (0-1) are doubles
   For i = 1 To 2
      If Not (IsValidDouble(txtInt(i).Text)) Or Len(txtInt(i).Text) = 0 Then
         'tabGas.Tab = 0
         sValidate = sNAmes(i) & VNOTDOUBLE
         Call MoveToTextBox(txtInt(i))
         GoTo ValidationError
      End If
   Next i
   
   
   'Set up the screen
   Screen.MousePointer = vbHourglass
'   Load frmGasData
'   If frmGasData.RetVal = vbCancel Then
'      Unload frmGasData
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
'   Else
'      'Call frmCuttingsHeader.Initialise(False, False)  ## see comment above
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
'      frmGasData.Show vbModal
'   End If
   
   'sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
   
   'AS-20140819: add SumInversedROP, MinDepth and MaxDepth columns
   sSql = "SELECT MIN(ROP) AS MinROP, MAX(ROP) AS MaxROP, SUM(ROP) AS SumROP, COUNT(DepthMD) AS NumRecs" ',C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
'   sSQL = sSQL & ", MIN(Torque) MinTorque, MAX(Torque) MaxTorque, SUM(Torque) SumTorque "
'   sSQL = sSQL & ", MIN(WOB) MinWOB, MAX(WOB) MaxWOB, SUM(WOB) SumWOB "
'   sSQL = sSQL & ", MIN(FlowRate) MinFlowRate, MAX(FlowRate) MaxFlowRate, SUM(FlowRate) SumFlowRate "
'   sSQL = sSQL & ", MIN(SPP) MinSPP, MAX(SPP) MaxSPP, SUM(SPP) SumSPP "
   sSql = sSql & ", SUM(1/ROP) AS SumInversedROP, MIN(DepthMD) as MinDepth, Max(DepthMD) as MaxDepth "
   sSql = sSql & " FROM tblMLData " _
      & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
   'szSQL = szSQL & " AND TotalGas>=0"
   sTopDepth = Format(txtInt(1).Text, "0.00") 'vDepth, "0.00")
   sTopDepth = cu.storeY("tblMLData", "DepthMD", txtInt(1).Text)
   'Add factor to cover depth
   sTopDepth = sTopDepth - 0.01
   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
   sBottomDepth = Format(txtInt(2).Text, "0.00")  'vDepth, "0.00")
   sBottomDepth = cu.storeY("tblMLData", "DepthMD", txtInt(2).Text)
   'Add factor to cover depth
   sBottomDepth = sBottomDepth + 0.01
   sSql = sSql & " AND (DepthMD >= " & sTopDepth & " AND DepthMD <= " & sBottomDepth & ")"
   'szSQL = szSQL & "ORDER BY LagDepthMD "
   
   Set rs = Nothing
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
   Set rs.ActiveConnection = Nothing
   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
   RWEB_Close
    
              
   On Error GoTo err_handler
   If rs.State = adStateOpen Then
      If rs.RecordCount = 0 Then
         MsgBox "No records between " & txtInt(1).Text _
            & " and " & txtInt(2).Text, vbInformation + vbOK, "No Data"
         GoTo exit_sub
      End If
   
      'AS-20140819: change formula for average ROP calculation
      Dim dblAvgROP As Double
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       If condition base on setting
'-------------------------------------------------------------------------------
      
      If mdiGeois.mnuFileROPStandard.CHECKED Then
         'old formula:
         dblAvgROP = rs.fields("SumROP").value / rs.fields("NumRecs").value
      Else
         If mdiGeois.mnuFileROPOvertime.CHECKED Then
            'new formula:
            dblAvgROP = (rs.fields("MaxDepth").value - rs.fields("MinDepth").value) / rs.fields("SumInversedROP").value
         End If
      End If
      
      'ROP
      txtInt(3).Text = Format(cu.getX("tblMLData", "ROP", rs.fields("MinROP").value), "0.00")
      txtInt(4).Text = Format(cu.getX("tblMLData", "ROP", rs.fields("MaxROP").value), "0.00")
      txtInt(5).Text = Format(cu.getX("tblMLData", "ROP", dblAvgROP), "0.00")
    
   Else
      MsgBox "No records between " & txtInt(1).Text _
         & " and " & txtInt(2).Text, vbInformation + vbOK, "No Data"
      GoTo exit_sub
   End If
   
'   sString = sString & frmMorning.sReportText
'
'   i = txtInt(6).SelStart
'   sOld = txtInt(6).Text
'   txtInt(6).Text = Left$(sOld, i) & _
'   sString & _
'   Mid$(sOld, i + 1, Len(sOld))
   
ValidationError:

exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".AutoQuery"
   Resume exit_sub
End Sub

Private Sub btnCancel_Click()
    Retval = Cancel
    'btnOK.left = lOldButtonLeft
    Hide
End Sub

Private Sub btnOK_Click()
    On Error Resume Next
    If ValidateInterval Then
        'btnOK.left = lOldButtonLeft
        Retval = ok
        Hide
    End If
End Sub

Private Function ValidateInterval() As Boolean
On Error Resume Next
    Dim sValidate As String
    Dim i As Integer
    Dim sNAmes As Variant
    sNAmes = Array("", "Interval Top", _
                    "Interval Bottom", "ROP_Minimum", _
                    "ROP_Maximum", "ROP_Average", _
                    "Descriptions", "Comments")
                    
    
    
    sValidate = ""
    ValidateInterval = False
    
    For i = 6 To 7
        If Not (Len(txtInt(i).Text) > 0) Then
            txtInt(i).Text = " "
        End If
    Next i

    ' Interval* fields  are mandatory
    For i = 1 To 2
        If Not (IsValidMandatory(txtInt(i).Text)) Then
            sValidate = sNAmes(i) & VMANDATORY
            Call MoveToTextBox(txtInt(i))
            GoTo ValidationError
        End If
    Next i
    
    
    ' Fields (1-5) are doubles
    For i = 1 To 5
        If Not (IsValidDouble(txtInt(i).Text)) Then 'Or (Len(txtInt(i).Text) = 0) Then
            sValidate = sNAmes(i) & VNOTDOUBLE
            Call MoveToTextBox(txtInt(i))
            GoTo ValidationError
        End If
    Next i
    
    ValidateInterval = True
Exit Function
    

ValidationError:
    ' A validation error has occurred
     MsgBox (VERRORMSG & sValidate)
     ValidateInterval = False
 
End Function

Private Sub Form_Activate()
    txtInt(1).SetFocus
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim lBackColour As Long
  
   On Error Resume Next
   
   FontFormControls Me
   
   tbrInterpolateTopTVD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateTopTVD.Buttons(1).Image = 1
   
   tbrInterpolateBottomTVD.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateBottomTVD.Buttons(1).Image = 1
  
   'btnAddSample.Enabled = bWriteOK
   btnOK.Visible = bWriteOK
'   lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
'   For i = 1 To 7
'      txtInt(i).Locked = Not bWriteOK
'      txtInt(i).BackColor = lBackColour
'   Next
   
   LockFormControls Me
   btnCancel.Enabled = True
End Sub

Private Sub Form_Terminate()
Set cu = Nothing
End Sub

Private Sub tbrInterpolateBottomTVD_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtInt(2).Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtInt(2).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtInt(9).Text = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub tbrInterpolateTopTVD_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtInt(1).Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtInt(1).Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtInt(8).Text = Format$(oNewPoint.TrueVerticalDepth - dblRigRT, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub txtInt_KeyPress(Index As Integer, KeyAscii As Integer)
   If Index > 5 Then Exit Sub
   If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


