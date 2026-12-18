VERSION 5.00
Begin VB.Form frmSurveyAddPoint 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Survey Point"
   ClientHeight    =   1980
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5175
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   Icon            =   "frmSurveyAddInterpolate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1980
   ScaleWidth      =   5175
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTVDElevationCode 
      Height          =   315
      Left            =   2010
      TabIndex        =   11
      Top             =   1560
      Width           =   1425
   End
   Begin VB.TextBox txtTVDRT 
      Height          =   315
      Left            =   2010
      TabIndex        =   8
      Top             =   1200
      Width           =   1425
   End
   Begin VB.TextBox txtAzimuth 
      Height          =   315
      Left            =   2010
      TabIndex        =   5
      Top             =   855
      Width           =   1425
   End
   Begin VB.TextBox txtInclination 
      Height          =   315
      Left            =   2010
      TabIndex        =   3
      Top             =   480
      Width           =   1425
   End
   Begin VB.TextBox txtMeasuredDepth 
      Height          =   315
      Left            =   2010
      TabIndex        =   1
      Top             =   120
      Width           =   1425
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3810
      TabIndex        =   7
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Add Point"
      Default         =   -1  'True
      Height          =   375
      Left            =   3810
      TabIndex        =   6
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblTVDElevationCode 
      Caption         =   "TVDx"
      Height          =   195
      Left            =   210
      TabIndex        =   10
      Top             =   1665
      Width           =   1725
   End
   Begin VB.Label lblTVDRT 
      Caption         =   "TVDRT (x)"
      Height          =   195
      Left            =   210
      TabIndex        =   9
      Top             =   1260
      Width           =   1725
   End
   Begin VB.Label lblAzimuth 
      Caption         =   "Azimuth (x)"
      Height          =   195
      Left            =   210
      TabIndex        =   4
      Top             =   900
      Width           =   1725
   End
   Begin VB.Label lblInclination 
      Caption         =   "Inclination (x)"
      Height          =   195
      Left            =   210
      TabIndex        =   2
      Top             =   540
      Width           =   1725
   End
   Begin VB.Label lblMeasuredDepth 
      Caption         =   "Measured Depth (x)"
      Height          =   195
      Left            =   210
      TabIndex        =   0
      Top             =   180
      Width           =   1725
   End
End
Attribute VB_Name = "frmSurveyAddPoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public bOK As Boolean
Public dblMeasuredDepth As Double
Public dblInclination As Double
Public dblAzimuth As Double

Public sSurveyID As String

Public nDecMD As Integer
Public nDecInc As Integer
Public nDecAz As Integer

Private iMode As Integer


Private Sub CancelButton_Click()
   Unload Me
End Sub

'Perubahan add function for get label permanent datum
'Add YFC 20140128
Private Function getLabelPermanenDatum() As String
    Dim strLabel As String
    Dim rs As ADODB.Recordset
    Dim sSql As String
    
    Set rs = New ADODB.Recordset
    sSql = "Select Elevation_Code  from LU_Well_Elevations Where WEAuto = (SELECT Top 1 WEAuto FROM Well_Table WHERE Seq = " & SqlChar(Current.Well.ID) & ")"
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then
        strLabel = rs.fields("Elevation_Code").Value
    End If
    Set rs.ActiveConnection = Nothing
    RWEB_Close
        
    getLabelPermanenDatum = strLabel
End Function

'Perubahan add function for get value rt above datum from edit well
'Add YFC 20140128
Private Function getRTAboveDatum() As Variant
    Dim dblValue As Variant
    Dim rs As ADODB.Recordset
    Dim sSql As String
    Dim cu As PDSIUOM.UOM
    
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    
    Set rs = New ADODB.Recordset
    sSql = "Select Top 1 Rig_RT_above_Datum from Well_Table WHERE Seq = " & SqlChar(Current.Well.ID) & ""
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then
        dblValue = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.fields("Rig_RT_above_Datum"))
    End If
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    getRTAboveDatum = dblValue
End Function


Private Sub Form_Load()
Dim oCU As PDSIUOM.UOM
Dim sCap As String

   bOK = False
      
   Set oCU = New PDSIUOM.UOM
   oCU.connectionString = cnRweb.connectionString
   oCU.Load oCU.connectionString, Cur_DisplayUnit
   
   sCap = lblMeasuredDepth.Caption
   lblMeasuredDepth.Caption = Replace(sCap, "(x", "(" & oCU.Label("Dir_Survey_Station", "Survey_Depth"))
   
   sCap = lblInclination.Caption
   lblInclination.Caption = Replace(sCap, "(x", "(" & oCU.Label("Dir_Survey_Station", "Inclination"))
   
   sCap = lblAzimuth.Caption
   lblAzimuth.Caption = Replace(sCap, "(x", "(" & oCU.Label("Dir_Survey_Station", "Azimuth"))
   
   sCap = lblTVDRT.Caption
   lblTVDRT.Caption = Replace(sCap, "(x", "(" & oCU.Label("Dir_Survey_Station", "TVDRT"))
   
   'Perubahan add text and label tv delevation code
    'Add YFC 20140128
   sCap = lblTVDElevationCode.Caption
   lblTVDElevationCode.Caption = Replace(sCap, "x", getLabelPermanenDatum())
End Sub


Private Sub ShowControls(ByVal bEnable As Boolean)
   
'   lblInclination.Visible = bEnable
'   lblInclination.Enabled = bEnable
'   lblAzimuth.Visible = bEnable
'   lblAzimuth.Enabled = bEnable
   
   txtInclination.Locked = Not bEnable
   If bEnable Then
      txtInclination.BackColor = vbWindowBackground
   Else
      txtInclination.BackColor = vb3DFace
   End If
'   txtInclination.Visible = bEnable

   txtAzimuth.Locked = Not bEnable
   If bEnable Then
      txtAzimuth.BackColor = vbWindowBackground
   Else
      txtAzimuth.BackColor = vb3DFace
   End If
'   txtAzimuth.Visible = bEnable

   txtTVDRT.Locked = Not bEnable
   If bEnable Then
      txtTVDRT.BackColor = vbWindowBackground
   Else
      txtTVDRT.BackColor = vb3DFace
   End If
   
   txtTVDElevationCode.Locked = Not bEnable
   If bEnable Then
      txtTVDElevationCode.BackColor = vbWindowBackground
   Else
      txtTVDElevationCode.BackColor = vb3DFace
   End If
   

   If bEnable Then
      lblTVDRT.Visible = False
      lblTVDRT.Enabled = False
      
      txtTVDRT.Visible = False
      txtTVDRT.Enabled = False
      
      lblTVDElevationCode.Visible = False
      lblTVDElevationCode.Enabled = False
      
      txtTVDElevationCode.Visible = False
      txtTVDElevationCode.Enabled = False
   End If
End Sub


Public Sub Init_InterpolateMode()
   iMode = 1
   Me.Caption = "Add Interpolated Survey Point"
   
   txtMeasuredDepth.Text = Format$(dblMeasuredDepth, "0." & String(nDecMD, "0"))
   
   OKButton.Caption = "Interpolate"

   ShowControls False
End Sub


Public Sub Init_AddSurveyPointMode()
   iMode = 0
   Me.Caption = "Add Survey Point"
   
   txtMeasuredDepth.Text = Format$(dblMeasuredDepth, "0." & String(nDecMD, "0"))
   txtAzimuth.Text = Format$(dblAzimuth, "0." & String(nDecAz, "0"))
   txtInclination.Text = Format$(dblInclination, "0." & String(nDecInc, "0"))

   ShowControls True
End Sub


Private Sub OKButton_Click()
Dim oSurveyPoint As cSurveyPoint

   If IsNumeric(txtMeasuredDepth.Text) Then
      dblMeasuredDepth = CDbl(txtMeasuredDepth.Text)
   Else
      dblMeasuredDepth = 0
   End If
   
   If IsNumeric(txtAzimuth.Text) Then
      dblAzimuth = CDbl(txtAzimuth.Text)
   Else
      dblAzimuth = 0
   End If
   
   If IsNumeric(txtInclination.Text) Then
      dblInclination = CDbl(txtInclination.Text)
   Else
      dblInclination = 0
   End If
   
   If OKButton.Caption = "Interpolate" Then
      txtAzimuth.Text = ""
      txtInclination.Text = ""
      txtTVDRT.Text = ""
      txtTVDElevationCode.Text = ""
   
   
      Set oSurveyPoint = InterpolatePoint(dblMeasuredDepth, sSurveyID, , nDecMD)
      If Not (oSurveyPoint Is Nothing) Then
         txtAzimuth.Text = Format$(oSurveyPoint.Azimuth, "0.00")
         txtInclination.Text = Format$(oSurveyPoint.Inclination, "0.00")
         txtTVDRT.Text = Format$(oSurveyPoint.TrueVerticalDepth, "0.00")
         'Perubahan perhitungan untuk mendapatkan tvd elevation code yaitu tvdelevation = tvdrt - rtabovedatum from edit well
         'Add YFC 20140128
         txtTVDElevationCode.Text = Format$(CDbl(txtTVDRT.Text) - CDbl(getRTAboveDatum()), "0.00")
         OKButton.Caption = "Add Point"
      End If
      Exit Sub
   End If
   
   bOK = True
   Unload Me
End Sub

Private Sub txtAzimuth_GotFocus()
   txtAzimuth.SelStart = 0
   txtAzimuth.SelLength = Len(txtAzimuth.Text)
End Sub

Private Sub txtInclination_GotFocus()
   txtInclination.SelStart = 0
   txtInclination.SelLength = Len(txtInclination.Text)
End Sub

Private Sub txtMeasuredDepth_Change()
   If iMode = 1 Then
      OKButton.Caption = "Interpolate"
   End If
End Sub

Private Sub txtMeasuredDepth_GotFocus()
   txtMeasuredDepth.SelStart = 0
   txtMeasuredDepth.SelLength = Len(txtMeasuredDepth.Text)
End Sub

