VERSION 5.00
Begin VB.Form frmWLPressureDataHeaderAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Pressure Data"
   ClientHeight    =   5505
   ClientLeft      =   1110
   ClientTop       =   660
   ClientWidth     =   8955
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   73
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   8955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   330
      TabIndex        =   26
      Top             =   4890
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Suite / Run Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   120
      TabIndex        =   17
      Top             =   120
      Width           =   8655
      Begin VB.TextBox txtSuiteNumber 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   360
         Width           =   2415
      End
      Begin VB.TextBox txtRunNumber 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   360
         Width           =   2175
      End
      Begin VB.TextBox txtToolDescription 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   840
         Width           =   2415
      End
      Begin VB.TextBox txtRunDate 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Suite Number:"
         Height          =   255
         Left            =   600
         TabIndex        =   25
         Top             =   420
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Run Number:"
         Height          =   255
         Left            =   5040
         TabIndex        =   24
         Top             =   420
         Width           =   1215
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Description:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   23
         Top             =   900
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Run Date:"
         Height          =   255
         Left            =   5040
         TabIndex        =   22
         Top             =   900
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   7290
      TabIndex        =   15
      Top             =   4890
      Width           =   1215
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "OK"
      Height          =   375
      Left            =   5850
      TabIndex        =   14
      Top             =   4890
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tool Description"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3045
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   8655
      Begin VB.TextBox txtComments 
         DataField       =   "Comments"
         DataSource      =   "dsPressureHeader"
         Height          =   735
         Left            =   1920
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   2160
         Width           =   6615
      End
      Begin VB.TextBox txtStrainGaugeType 
         DataField       =   "Strain Gauge Type"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   6360
         MaxLength       =   50
         TabIndex        =   6
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox txtQuartzGaugeType 
         DataField       =   "Quartz Gauge Type"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   6360
         MaxLength       =   50
         TabIndex        =   5
         Top             =   240
         Width           =   2175
      End
      Begin VB.TextBox txtToolConfiguration 
         DataField       =   "Tool Configuration"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   1920
         MaxLength       =   100
         TabIndex        =   3
         Top             =   1680
         Width           =   6615
      End
      Begin VB.TextBox txtProbeDiameter 
         DataField       =   "Probe Diameter"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox txtProbeType 
         DataField       =   "Probe Type"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   1920
         MaxLength       =   25
         TabIndex        =   1
         Top             =   720
         Width           =   2415
      End
      Begin VB.TextBox txtToolType 
         DataField       =   "Tool Type"
         DataSource      =   "dsPressureHeader"
         Height          =   315
         Left            =   1920
         MaxLength       =   25
         TabIndex        =   0
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "General Comments:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   16
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Strain Gauge Type:"
         Height          =   255
         Index           =   6
         Left            =   4560
         TabIndex        =   13
         Top             =   780
         Width           =   1695
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Type:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   12
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Quartz Gauge Type:"
         Height          =   255
         Index           =   4
         Left            =   4440
         TabIndex        =   11
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Tool Configuration:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   1740
         Width           =   1695
      End
      Begin VB.Label lblProbeDiameter 
         Alignment       =   1  'Right Justify
         Caption         =   "Probe Diameter"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1260
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Probe Type:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   8
         Top             =   780
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmWLPressureDataHeaderAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rs_PressureHeader As ADODB.Recordset
'Private db As DAO.Database
Private DataChanged As Boolean

'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field




Private Sub btnCancel_Click()
  Unload Me
End Sub

Private Sub btnOK_Click()
    Dim bError As Boolean
    Dim X As Variant
    
    On Error GoTo err_handler
    
    bError = ValidateHeader
    DataChanged = False
    
    
    If bError Then
      If rs_PressureHeader.RecordCount = 0 Then
         rs_PressureHeader.AddNew
         rs_PressureHeader.Fields("WPHAuto").value = CreateGUID
         rs_PressureHeader.Fields("WRAuto").value = _
           frmWLPressureHeader.lCurrentLoggingRun
      End If
        
      If txtToolType.DataChanged Then
        rs_PressureHeader!Tool_Type = txtToolType
        DataChanged = True
      End If
      
      If txtProbeType.DataChanged Then
        rs_PressureHeader!Probe_Type = txtProbeType
        DataChanged = True
      End If
      
'
      If txtProbeDiameter.DataChanged Then
        If IsNumeric(txtProbeDiameter) Then
          Set fld = rs_PressureHeader.Fields("Probe_Diameter")
          X = txtProbeDiameter.Text
          rs_PressureHeader!Probe_Diameter = cu.storeY(stbl, fld.Name, X)
          DataChanged = True
        ' rs_PressureHeader!Probe_Diameter = txtProbeDiameter
        End If
      End If
      
      If txtToolConfiguration.DataChanged Then
        rs_PressureHeader!Tool_Configuration = txtToolConfiguration
        DataChanged = True
      End If
      
      If txtQuartzGaugeType.DataChanged Then
        rs_PressureHeader!Quartz_Gauge_Type = txtQuartzGaugeType
        DataChanged = True
      End If
      
      If txtStrainGaugeType.DataChanged Then
        rs_PressureHeader!Strain_Gauge_Type = txtStrainGaugeType
        DataChanged = True
      End If
      
      If txtComments.DataChanged Then
        rs_PressureHeader![Comments] = txtComments
        DataChanged = True
      End If
      
      If DataChanged Then
        rs_PressureHeader.Update
        
        RWEB_Open
        Set rs_PressureHeader.ActiveConnection = cnRweb
        rs_PressureHeader.UpdateBatch
        Set rs_PressureHeader.ActiveConnection = Nothing
        RWEB_Close
      End If
      
      Unload Me
      
    End If
    
       
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
  Resume exit_sub
      
End Sub

Private Function ValidateHeader()
    Dim sError As String
        'Test Tool String Length
        If Not Len(Trim(txtToolType.Text)) > 0 Then
            sError = "Tool Type" & VMANDATORY
            Call MoveToTextBox(txtToolType)
            GoTo ValidationError
        End If
        'Test Probe String Length
        If Not Len(Trim(txtProbeDiameter.Text)) > 0 Then
            sError = "Probe Diameter" & VMANDATORY
            Call MoveToTextBox(txtProbeDiameter)
            GoTo ValidationError
        End If
        'Test Fields for Valid Data
        If Not (IsValidDouble(txtProbeDiameter.Text)) Then
            sError = "Probe Diameter " & VNOTDOUBLE
            Call MoveToTextBox(txtProbeDiameter)
            GoTo ValidationError
        End If
        ValidateHeader = True
        Exit Function
ValidationError:
        ' A validation error has occurred
        
        MsgBox (VERRORMSG & sError)
        ValidateHeader = False

End Function

Private Sub cmdDelete_Click()
  Dim iresp As Integer
  
  On Error GoTo err_handler

  iresp = MsgBox("Are you Sure?", vbYesNo + vbQuestion, "Confirm Delete?")
  If iresp = vbYes Then
    rs_PressureHeader.Delete
    RWEB_Open
    Set rs_PressureHeader.ActiveConnection = cnRweb
    rs_PressureHeader.UpdateBatch
    Set rs_PressureHeader.ActiveConnection = Nothing
    RWEB_Close
    MsgBox "Pressure record deleted.", vbOKOnly
    Unload Me
  End If
     
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdDelete_Click"
  Resume exit_sub
        
End Sub

Private Sub Form_Load()
Dim lCurrentLoggingSuite As String
Dim lCurrentLoggingRun As String
Dim lCurrentType As String
Dim sSql As String
Dim lBackColour As Long
Dim sCap As String
Dim X As Variant

   On Error GoTo err_handler
  
   FontFormControls Me
   
' set units conversion object
  Set cu = frmWLPressureHeader.cu
  stbl = "Wireline_Pressure_Header_Table"


  lCurrentLoggingSuite = frmWLPressureHeader.lCurrentLoggingSuite
  lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
  lCurrentType = frmWLPressureHeader.lCurrentType
    
    
 'Initialise the data source.
   If lCurrentType = SWIRELINE Then
      Me.Caption = "Wireline Pressure Data"
      sSql = "SELECT WPHAuto, WRAuto, Tool_Type, Probe_Type, Tool_Configuration, " _
         & "Probe_Diameter, Quartz_Gauge_Type, Strain_Gauge_Type, Comments " _
         & "From Wireline_Pressure_Header_Table Where " _
         & "(Wireline_Pressure_Header_Table.WRAuto = " & SqlChar(lCurrentLoggingRun) & ")"
   ElseIf lCurrentType = SLWD Then
      Me.Caption = "LWD Pressure Data"
      sSql = "SELECT WPHAuto, WRAuto, Tool_Type, Probe_Type, Tool_Configuration, " _
         & "Probe_Diameter, Quartz_Gauge_Type, Strain_Gauge_Type, Comments " _
         & "From LWD_Pressure_Header_Table Where " _
         & "(LWD_Pressure_Header_Table.WRAuto = " & SqlChar(lCurrentLoggingRun) & ")"
   End If
  
    
  
  Set rs_PressureHeader = New ADODB.Recordset
  rs_PressureHeader.CursorLocation = adUseClient
  RWEB_Open
  rs_PressureHeader.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_PressureHeader.Properties("Update Criteria") = adCriteriaKey
  Set rs_PressureHeader.ActiveConnection = Nothing
  RWEB_Close
  
  
  If rs_PressureHeader.RecordCount = 0 Then
    txtToolType.Text = ""
    txtProbeType.Text = ""
    txtProbeDiameter.Text = ""
    txtQuartzGaugeType.Text = ""
    txtStrainGaugeType.Text = ""
    txtToolConfiguration.Text = ""
    txtComments.Text = ""
    cmdDelete.Enabled = False
    Set fld = rs_PressureHeader.Fields("Probe_Diameter")
    lblProbeDiameter.Caption = lblProbeDiameter.Caption _
      & " (" & cu.Label(stbl, fld.Name) & ")"
    ControlsChanged Me, True
  Else
    txtToolType = IIf(IsNull(rs_PressureHeader!Tool_Type), "", _
      rs_PressureHeader!Tool_Type)
    txtProbeType = IIf(IsNull(rs_PressureHeader!Probe_Type), "", _
      rs_PressureHeader!Probe_Type)
      
'   UOM conversion on Probe Diameter
'    txtProbeDiameter = IIf(IsNull(rs_PressureHeader!Probe_Diameter), "", _
'      rs_PressureHeader!Probe_Diameter)
    Set fld = rs_PressureHeader.Fields("Probe_Diameter")
    X = cu.getX(stbl, fld.Name, fld.value)
    If cu.Label = "mm" Then
      txtProbeDiameter.Text = Format(X, "0")
    Else
      txtProbeDiameter.Text = Format(X, "0.000")
    End If
    lblProbeDiameter.Caption = lblProbeDiameter.Caption & " (" & cu.Label & ")"
    
    
    txtQuartzGaugeType = IIf(IsNull(rs_PressureHeader!Quartz_Gauge_Type), "", _
      rs_PressureHeader!Quartz_Gauge_Type)
    txtStrainGaugeType = IIf(IsNull(rs_PressureHeader!Strain_Gauge_Type), "", _
      rs_PressureHeader!Strain_Gauge_Type)
    txtToolConfiguration = IIf(IsNull(rs_PressureHeader!Tool_Configuration), "", _
      rs_PressureHeader!Tool_Configuration)
    txtComments = IIf(IsNull(rs_PressureHeader![Comments]), "", _
      rs_PressureHeader![Comments])
    cmdDelete.Enabled = bWriteOK
    ControlsChanged Me, False
  End If
  
' Setup the text box attributes.
  lBackColour = IIf(bWriteOK, EDIT_BACKCOLOUR, NOEDIT_BACKCOLOUR)
  txtSuiteNumber.Text = IIf(IsNull(frmWLPressureHeader.SuiteNo), "", frmWLPressureHeader.SuiteNo)
  
  txtRunNumber.Text = frmWLPressureHeader.RunNo
  
  txtToolDescription.Text = IIf(IsNull(frmWLPressureHeader.sCurrentToolString), _
    "", frmWLPressureHeader.sCurrentToolString)
  
  txtRunDate.Text = IIf(IsNull(frmWLPressureHeader.dCurrentRunDate), "", _
    Format(frmWLPressureHeader.dCurrentRunDate, sDATEFORMAT))
  
   'Security
'  txtToolType.BackColor = lBackColour
'  txtToolType.Locked = Not bWriteOK
'
'  txtProbeType.BackColor = lBackColour
'  txtProbeType.Locked = Not bWriteOK
'
'  txtProbeDiameter.BackColor = lBackColour
'  txtProbeDiameter.Locked = Not bWriteOK
'
'  txtToolConfiguration.BackColor = lBackColour
'  txtToolConfiguration.Locked = Not bWriteOK
'
'  txtQuartzGaugeType.BackColor = lBackColour
'  txtQuartzGaugeType.Locked = Not bWriteOK
'
'  txtStrainGaugeType.BackColor = lBackColour
'  txtStrainGaugeType.Locked = Not bWriteOK
'
'  txtComments.BackColor = lBackColour
'  txtComments.Locked = Not bWriteOK
'
  btnOK.Visible = bWriteOK
       
   LockFormControls Me
   btnCancel.Enabled = True
   
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  If Not rs_PressureHeader Is Nothing Then
    rs_PressureHeader.Close
    Set rs_PressureHeader = Nothing
  End If
  
End Sub



Private Sub txtProbeDiameter_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case 27
      txtProbeDiameter = rs_PressureHeader!Probe_Diameter
  End Select
End Sub

Private Sub txtProbeDiameter_Validate(Cancel As Boolean)
  
  If Not IsValidDouble(txtProbeDiameter) Then
    If MsgBox("Data must be numeric", vbOKCancel, "Input Error") = vbOK Then
      Call MoveToTextBox(txtProbeDiameter)
      Cancel = True
    End If
  End If
  
End Sub

Private Sub txtProbeType_KeyPress(KeyAscii As Integer)
 Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub






Private Sub txtQuartzGaugeType_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub



Private Sub txtStrainGaugeType_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub txtToolConfiguration_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub txtToolType_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
  
End Sub
