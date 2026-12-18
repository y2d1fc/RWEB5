VERSION 5.00
Begin VB.Form frmSurveyGlobalUpdate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "TVD Global Update"
   ClientHeight    =   8340
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8580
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
   Icon            =   "frmSurveyGlobalUpdate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8340
   ScaleWidth      =   8580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtHistory 
      Height          =   3915
      Left            =   210
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   12
      Text            =   "frmSurveyGlobalUpdate.frx":000C
      Top             =   3840
      Width           =   8175
   End
   Begin VB.CheckBox chkMorningReportIntervals 
      Caption         =   "Morning Report Intervals"
      Height          =   315
      Left            =   210
      TabIndex        =   9
      Top             =   2280
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkTargets 
      Caption         =   "Targets"
      Enabled         =   0   'False
      Height          =   315
      Left            =   210
      TabIndex        =   1
      Top             =   480
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CheckBox chkWellDetails 
      Caption         =   "Well Details"
      Height          =   315
      Left            =   210
      TabIndex        =   0
      Top             =   180
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkWireline 
      Caption         =   "Wireline Pressures"
      Height          =   315
      Left            =   210
      TabIndex        =   7
      Top             =   2580
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkMorningReports 
      Caption         =   "Morning Reports"
      Height          =   315
      Left            =   210
      TabIndex        =   6
      Top             =   1980
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkLogging 
      Caption         =   "Logging"
      Height          =   315
      Left            =   210
      TabIndex        =   5
      Top             =   1680
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkCasing 
      Caption         =   "Casing"
      Height          =   315
      Left            =   210
      TabIndex        =   2
      Top             =   780
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkActualFormation 
      Caption         =   "Actual Formations"
      Height          =   315
      Left            =   210
      TabIndex        =   4
      Top             =   1380
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkPrognosedFormation 
      Caption         =   "Prognosed Formations"
      Enabled         =   0   'False
      Height          =   315
      Left            =   210
      TabIndex        =   3
      Top             =   1080
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Update"
      Height          =   375
      Left            =   2910
      TabIndex        =   8
      Top             =   7860
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Processing History:"
      Height          =   195
      Left            =   210
      TabIndex        =   13
      Top             =   3600
      Width           =   1620
   End
   Begin VB.Label lblProcess 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label2"
      ForeColor       =   &H0000FF00&
      Height          =   285
      Left            =   1470
      TabIndex        =   11
      Top             =   3120
      Width           =   4365
   End
   Begin VB.Label Label1 
      Caption         =   "Processing:"
      Height          =   285
      Left            =   210
      TabIndex        =   10
      Top             =   3150
      Width           =   1245
   End
End
Attribute VB_Name = "frmSurveyGlobalUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public sSurveyID As String
Dim dblRigRT As Double

Dim sErrTxt As String
Dim sSection As String
Dim cu As PDSIUOM.UOM
Dim sRecID As String


'Private Sub CancelButton_Click()
'   Unload Me
'End Sub

Private Sub Form_Load()
   'CancelButton.Cancel = True
   OKButton.default = True
   lblProcess.Caption = ""
   txtHistory.Text = ""
   
    ' ## Module security for edit well
    If Not modMain.blnWriteWellMaint Then
        Me.chkActualFormation.Enabled = modMain.blnWriteWellMaint
        Me.chkCasing.Enabled = modMain.blnWriteWellMaint
        Me.chkPrognosedFormation.Enabled = modMain.blnWriteWellMaint
        Me.chkTargets.Enabled = modMain.blnWriteWellMaint
        Me.chkWellDetails.Enabled = modMain.blnWriteWellMaint
        
        Me.chkActualFormation.Value = vbUnchecked
        Me.chkCasing.Value = vbUnchecked
        Me.chkPrognosedFormation.Value = vbUnchecked
        Me.chkTargets.Value = vbUnchecked
        Me.chkWellDetails.Value = vbUnchecked
    End If

    If Not modMain.blnWriteLogging Then
        Me.chkLogging.Enabled = False
        Me.chkLogging.Value = vbUnchecked
    End If
    
    If Not modMain.blnWriteMorningReport Then
        Me.chkMorningReportIntervals.Enabled = False
        Me.chkMorningReports.Enabled = False
        Me.chkMorningReportIntervals.Value = vbUnchecked
        Me.chkMorningReports.Value = vbUnchecked
    End If

    If Not modMain.blnWritePressure Then
        Me.chkWireline.Enabled = False
        Me.chkWireline.Value = vbUnchecked
    End If
   
   
End Sub


Private Sub Form_Resize()
   OKButton.Move (Me.ScaleWidth - OKButton.Width) / 2

End Sub

Private Sub OKButton_Click()
Dim ors As ADODB.Recordset
Dim sSql As String
Dim oNewPoint As cSurveyPoint
Dim dblMD As Double


Dim colPressurePoint As Collection
Dim colGradientID As Collection
Dim colViewID As Collection
Dim lVar As Long
Dim lErr As Long
Dim GradPointArr() As String
Dim nPoints As Long
Dim XArr() As Double, yArr() As Double
Dim dblSlope As Double, dblYSection As Double, dblRSquared As Double
Dim dblGradient As Double

Dim XArrSI() As Double, yArrSI() As Double
Dim dblSlopeSI As Double, dblYSectionSI As Double, dblRSquaredSI As Double
Dim dblGradientSI As Double

Dim lPoints As Long
'Dim bGradientChanged As Boolean
Dim oRSGradient As ADODB.Recordset
Dim dblNewPressureStart As Double, dblNewPressureEnd As Double
Dim dblNewDepthStart As Double, dblNewDepthEnd As Double
Dim bGradientChanged As Boolean
Dim dblMinX As Double, dblMaxX As Double
Dim dblMinY As Double, dblMaxY As Double
Dim dblOrig As Double
Dim dblNew As Double
Dim sTheView As String
Dim lTheGrouping As Long
Dim sItemID As String
Dim dblShiftX As Double
Dim dblShiftY As Double
Dim oRSTemp As ADODB.Recordset
Dim sSeriesID As String
Dim dblVar As Double

   On Error GoTo err_handler
   
   'OKButton.Enabled = False
   Me.Enabled = False
   
   If chkWireline.Value = vbChecked Then
      If MsgBox("Pressure Views could be changed due to TVD depth changes." & vbCr & vbCr & "Do wish to continue?", vbQuestion + vbYesNo, "Global Update") = vbNo Then
         GoTo exit_sub
      End If
   End If

   Screen.MousePointer = vbHourglass
   txtHistory.Text = ""
   
   RWEB_Open
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   dblRigRT = 0
   
   sSql = "SELECT Rig_RT_Above_datum "  'Northing,Easting,
   sSql = sSql & " FROM Well_Table "
   sSql = sSql & " WHERE Seq=" & SqlChar(Current.Well.ID)
   ReleaseObject ors
   Set ors = New ADODB.Recordset
   ors.CursorLocation = adUseClient
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   
   If Not (ors Is Nothing) Then
      If ors.State = adStateOpen Then
         If Not IsNull(ors.fields("Rig_RT_Above_datum").Value) Then
            dblRigRT = cu.getX("Well_Table", "Rig_RT_Above_datum", ors.fields("Rig_RT_Above_datum").Value)
         End If
      End If
   End If
   
   'Update Well Details
   If chkWellDetails.Value = vbChecked Then
      
      sSection = "Well Details"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      
      If Current.Well.ID <> Current.Well.HoleID Then
         sSql = "SELECT Planned_TD, Post_Drill_TD"
         sSql = sSql & " FROM Well_Table "
         sSql = sSql & " WHERE Seq = " & SqlChar(Current.Well.ID)
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         
         If ors.State = adStateOpen Then
            If Not IsNull(ors.fields("Planned_TD").Value) Then
               dblMD = cu.getX("Well_Table", "Planned_TD", ors.fields("Planned_TD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Table"
                     sSql = sSql & " SET Planned_TVDSS =" & cu.storeY("Well_Table", "Planned_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
                     sSql = sSql & " WHERE Seq = " & SqlChar(Current.Well.ID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  
                  sErrTxt = sErrTxt & sSection & " - Planned TD: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            End If
            
   '         ReleaseObject ors
            If Not IsNull(ors.fields("Post_Drill_TD").Value) Then
               dblMD = cu.getX("Well_Table", "Post_Drill_TD", ors.fields("Post_Drill_TD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Table"
                     sSql = sSql & " SET Post_Drill_TVDSS =" & cu.storeY("Well_Table", "Post_Drill_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
                     sSql = sSql & " WHERE Seq = " & SqlChar(Current.Well.ID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Post Drill TD: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
      
         End If
      End If
      
      'Sidetrack portion
      sSql = "SELECT ko_Depth, td_drillermd"
      sSql = sSql & " FROM tblSidetrack "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         If Not IsNull(ors.fields("ko_Depth").Value) Then
            dblMD = cu.getX("tblSidetrack", "ko_Depth", ors.fields("ko_Depth").Value)
            Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
            If g_InterpolateError = "" Then
               If Not (oNewPoint Is Nothing) Then
                  sSql = "UPDATE tblSidetrack"
                  sSql = sSql & " SET ko_tvd =" & cu.storeY("tblSidetrack", "ko_tvd", oNewPoint.TrueVerticalDepth)
                  sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
                  RWEB_Open
                  cnRweb.Execute sSql
                  RWEB_Close
               End If
            Else
               If g_InterpolateError = "FATAL" Then
                  GoTo exit_sub
               End If
               sErrTxt = sErrTxt & sSection & " - Kick off Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
            End If
         End If
         
 '        ReleaseObject ors
         If Not IsNull(ors.fields("td_drillermd").Value) Then
            dblMD = cu.getX("tblSidetrack", "td_drillermd", ors.fields("td_drillermd").Value)
            Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
            If g_InterpolateError = "" Then
               If Not (oNewPoint Is Nothing) Then
                  sSql = "UPDATE tblSidetrack"
                  sSql = sSql & " SET td_drillertvdrt =" & cu.storeY("tblSidetrack", "td_drillertvdrt", oNewPoint.TrueVerticalDepth)
                  sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
                  RWEB_Open
                  cnRweb.Execute sSql
                  RWEB_Close
               End If
            Else
               If g_InterpolateError = "FATAL" Then
                  GoTo exit_sub
               End If
               sErrTxt = sErrTxt & sSection & " - Driller TD: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
            End If
         
         End If
   
      End If
      
   End If   'If chkWellDetails.Value = vbChecked Then
   
   
   'Update Targets
   If chkTargets.Value = vbChecked Then
      
      sSection = "Targets"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      
      sSql = "SELECT WTAuto,Target_md"
      sSql = sSql & " FROM Well_Targets_Table "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("WTAuto").Value
            If Not IsNull(ors.fields("Target_md").Value) Then
               dblMD = cu.getX("Well_Targets_Table", "Target_md", ors.fields("Target_md").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Targets_Table"
                     sSql = sSql & " SET Target_tvd =" & cu.storeY("Well_Targets_Table", "Target_tvd", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE WTAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Target Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            ors.MoveNext
         Loop
      End If
   End If
   
   
   'Update Casing
   If chkCasing.Value = vbChecked Then
      
      sSection = "Casing"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      
      sSql = "SELECT WCAuto,Shoe,Hole_Depth"
      sSql = sSql & " FROM Well_Casing_Table "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("WCAuto").Value
            If Not IsNull(ors.fields("Shoe").Value) Then
               dblMD = cu.getX("Well_Casing_Table", "Shoe", ors.fields("Shoe").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Casing_Table"
                     sSql = sSql & " SET Shoe_Depth_TVDRT =" & cu.storeY("Well_Casing_Table", "Shoe_Depth_TVDRT", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE WCAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Shoe Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            If Not IsNull(ors.fields("Hole_Depth").Value) Then
               dblMD = cu.getX("Well_Casing_Table", "Hole_Depth", ors.fields("Hole_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Casing_Table"
                     sSql = sSql & " SET Hole_Depth_TVDRT =" & cu.storeY("Well_Casing_Table", "Hole_Depth_TVDRT", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE WCAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Hole Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            ors.MoveNext
         Loop
      End If
   End If
   
   
   'Update Prognosed Formations
   If chkPrognosedFormation.Value = vbChecked Then
      
      sSection = "Predicted Formations"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      
      sSql = "SELECT FTAuto,Depth_Prognosis_MD"
      sSql = sSql & " FROM Well_Formation_Tops_Table "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("FTAuto").Value
            If Not IsNull(ors.fields("Depth_Prognosis_MD").Value) Then
               dblMD = cu.getX("Well_Formation_Tops_Table", "Depth_Prognosis_MD", ors.fields("Depth_Prognosis_MD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Formation_Tops_Table"
                     sSql = sSql & " SET Depth_Prognosis_TVD =" & cu.storeY("Well_Formation_Tops_Table", "Depth_Prognosis_TVD", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE FTAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Predicted MD: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   End If
   
   
   'Update Actual Formations
   If chkActualFormation.Value = vbChecked Then
      
      sSection = "Actual Formations"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      
      sSql = "SELECT FTAuto,Actual_Prognosis_MD"
      sSql = sSql & " FROM Well_Formation_Tops_Table "
      sSql = sSql & " WHERE HoleID = " & SqlChar(Current.Well.HoleID)
      
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("FTAuto").Value
            If Not IsNull(ors.fields("Actual_Prognosis_MD").Value) Then
               dblMD = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", ors.fields("Actual_Prognosis_MD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Well_Formation_Tops_Table"
                     sSql = sSql & " SET Actual_Prognosis_TVD =" & cu.storeY("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE FTAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Actual MD: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   End If
   
   
   'Update Logging Suites
   '======================
   If chkLogging.Value = vbChecked Then
      sSection = "Logging"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
   
      sSql = "SELECT WHAuto, HoleID, Loggers_Depth "
      sSql = sSql & " FROM Wireline_Header_Table "
      sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)

      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("WHAuto").Value
            If Not IsNull(ors.fields("Loggers_Depth").Value) Then
               dblMD = cu.getX("Wireline_Header_Table", "Loggers_Depth", ors.fields("Loggers_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Wireline_Header_Table"
                     sSql = sSql & " SET Loggers_DepthTVD =" & cu.storeY("Wireline_Header_Table", "Loggers_DepthTVD", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE WHAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " - Loggers Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   
   End If
   
   
   'Update Morning Reports
   '=======================
   If chkMorningReports.Value = vbChecked Then
      sSection = "Morning Reports"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
   
      sSql = "SELECT MRAuto, Report_Date, Report_Number, Midnight_Depth,Six_am_Depth "
      sSql = sSql & " FROM Morning_Report_Table "
      sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " ORDER BY Seq"

      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("MRAuto").Value
            
            lblProcess.Caption = sSection & " #" & ors.fields("Report_Number").Value & " " & Format$(ors.fields("Report_Date").Value, "dd-Mmm-yyyy")
            'lblProcess.Refresh
            DoEvents
            
            If Not IsNull(ors.fields("Midnight_Depth").Value) Then
               dblMD = cu.getX("Morning_Report_Table", "Midnight_Depth", ors.fields("Midnight_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Morning_Report_Table"
                     sSql = sSql & " SET Midnight_TVDRT =" & cu.storeY("Morning_Report_Table", "Midnight_TVDRT", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE MRAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " #" & ors.fields("Report_Number").Value & " " & Format$(ors.fields("Report_Date").Value, "dd-Mmm-yyyy") & " - Midnight Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            If Not IsNull(ors.fields("Six_am_Depth").Value) Then
               dblMD = cu.getX("Morning_Report_Table", "Six_am_Depth", ors.fields("Six_am_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Morning_Report_Table"
                     sSql = sSql & " SET Current_TVD =" & cu.storeY("Morning_Report_Table", "Current_TVD", oNewPoint.TrueVerticalDepth)
                     sSql = sSql & " WHERE MRAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " #" & ors.fields("Report_Number").Value & " " & Format$(ors.fields("Report_Date").Value, "dd-Mmm-yyyy") & " - Six AM Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   End If
   
   
   'Update Morning Report Intervals
   '================================
   If chkMorningReportIntervals.Value = vbChecked Then
      sSection = "Morning Report Intervals"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
      'TVDSS
   
      sSql = "SELECT ITAuto,Int_Date,Top_Depth,Bottom_Depth "
      sSql = sSql & " FROM Morning_Report_Table MRT INNER JOIN Interval_Table I ON MRT.MRAuto=I.MRAuto"
      sSql = sSql & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " ORDER BY MRT.Seq"

      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("ITAuto").Value
            
            lblProcess.Caption = sSection & " " & Format$(ors.fields("Int_Date").Value, "dd-Mmm-yyyy")
            'lblProcess.Refresh
            DoEvents
            
            If Not IsNull(ors.fields("Top_Depth").Value) Then
               dblMD = cu.getX("Interval_Table", "Top_Depth", ors.fields("Top_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Interval_Table"
                     sSql = sSql & " SET Top_Depth_TVD =" & cu.storeY("Interval_Table", "Top_Depth_TVD", oNewPoint.TrueVerticalDepth - dblRigRT)
                     sSql = sSql & " WHERE ITAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " " & Format$(ors.fields("Int_Date").Value, "dd-Mmm-yyyy") & " - Top Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            If Not IsNull(ors.fields("Bottom_Depth").Value) Then
               dblMD = cu.getX("Interval_Table", "Bottom_Depth", ors.fields("Bottom_Depth").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Interval_Table"
                     sSql = sSql & " SET Bottom_Depth_TVD =" & cu.storeY("Interval_Table", "Bottom_Depth_TVD", oNewPoint.TrueVerticalDepth - dblRigRT)
                     sSql = sSql & " WHERE ITAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " " & Format$(ors.fields("Int_Date").Value, "dd-Mmm-yyyy") & " - Bottom Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   
   End If


   'Update Wireline Pressure Data
   '==============================
   UpdateWirelinePressureData
   
   
   sErrTxt = sErrTxt & vbCrLf & "Process Completed" & vbCrLf
   
   txtHistory.Text = sErrTxt
   
   MsgBox "Global Update process completed", vbInformation

exit_sub:
   
   ReleaseObject ors
   ReleaseObject oRSTemp
   ReleaseObject oRSGradient
   RWEB_Close
   ReleaseObject cu
   Screen.MousePointer = vbDefault
   
   Me.Enabled = True
   
'   Unload Me
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".OKButton_Click()"
   Resume exit_sub
Resume
End Sub


Private Sub UpdateWirelinePressureData()
Dim sSql As String
Dim bChangedPressurePoint As Boolean
Dim ors As ADODB.Recordset
Dim oNewPoint As cSurveyPoint
Dim dblMD As Double

Dim colPressurePoint As Collection
Dim colGradientID As Collection
Dim colViewID As Collection
Dim lVar As Long
Dim lErr As Long
Dim GradPointArr() As String
Dim nPoints As Long
Dim XArr() As Double, yArr() As Double
Dim dblSlope As Double, dblYSection As Double, dblRSquared As Double
Dim dblGradient As Double

Dim XArrSI() As Double, yArrSI() As Double
Dim dblSlopeSI As Double, dblYSectionSI As Double, dblRSquaredSI As Double
Dim dblGradientSI As Double

Dim lPoints As Long
'Dim bGradientChanged As Boolean
Dim oRSGradient As ADODB.Recordset
Dim dblNewPressureStart As Double, dblNewPressureEnd As Double
Dim dblNewDepthStart As Double, dblNewDepthEnd As Double
Dim bGradientChanged As Boolean
Dim dblMinX As Double, dblMaxX As Double
Dim dblMinY As Double, dblMaxY As Double
Dim dblOrig As Double
Dim dblNew As Double
Dim sTheView As String
Dim lTheGrouping As Long
Dim sItemID As String
Dim dblShiftX As Double
Dim dblShiftY As Double
Dim dblShiftXSI As Double
Dim dblShiftYSI As Double

Dim oRSTemp As ADODB.Recordset
Dim sSeriesID As String
Dim dblVar As Double


   On Error GoTo err_handler

   'Update Wireline Pressure Data
   '==============================
   If chkWireline.Value = vbChecked Then
      sSection = "Wireline Pressure Data"
      sErrTxt = sErrTxt & vbCrLf & "Processing " & sSection & vbCrLf
      txtHistory.Text = sErrTxt
      
      lblProcess.Caption = sSection
      'lblProcess.Refresh
      DoEvents
   
      sSql = " SELECT  Suite,Run_Number,Pretest_Number, WPDAuto,Pretest_Depth_MD, Programmed_Depth_MD,Pretest_Depth_TVDSS "
      ' Pretest_Depth_TVDSS, Programmed_depth_TVDSS"
      sSql = sSql & " FROM (Wireline_Pressure_Data_Table WPD INNER JOIN Wireline_Run_Table WR ON WPD.WRAuto=WR.WRAuto) "
      sSql = sSql & "   INNER JOIN Wireline_Header_Table WH ON WR.WHAuto = WH.WHAuto "
      sSql = sSql & " WHERE WH.HoleId = " & SqlChar(Current.Well.HoleID)
      sSql = sSql & " ORDER BY WH.Suite,WR.Run_Number,Pretest_Number"
   
      Set ors = New ADODB.Recordset
      RWEB_Open
      ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set ors.ActiveConnection = Nothing
      RWEB_Close
      
      If ors.State = adStateOpen Then
         Do While Not ors.EOF
            sRecID = ors.fields("WPDAuto").Value
            bChangedPressurePoint = False
            
            lblProcess.Caption = sSection & " Suite: " & ors.fields("Suite").Value & " Run: " & ors.fields("Run_Number").Value
            'lblProcess.Refresh
            DoEvents
            
            If Not IsNull(ors.fields("Pretest_Depth_MD").Value) Then
               dblMD = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_MD", ors.fields("Pretest_Depth_MD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     If Not IsNull(ors.fields("Pretest_Depth_TVDSS").Value) Then
                        dblOrig = CDbl(ors.fields("Pretest_Depth_TVDSS").Value)
                        dblNew = CDbl(cu.storeY("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT))
                        dblOrig = Format(dblOrig, "0.000000")
                        dblNew = Format(dblNew, "0.000000")
                        'If oRS.Fields("Pretest_Depth_TVDSS").Value <> cu.storeY("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT) Then
                        If dblOrig <> dblNew Then
                           sSql = "UPDATE Wireline_Pressure_Data_Table"
                           sSql = sSql & " SET Pretest_Depth_TVDSS =" & cu.storeY("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
                           sSql = sSql & " WHERE WPDAuto = " & SqlChar(sRecID)
                           RWEB_Open
                           cnRweb.Execute sSql
                           RWEB_Close
                           
                           bChangedPressurePoint = True
                        End If
                     Else
                        sSql = "UPDATE Wireline_Pressure_Data_Table"
                        sSql = sSql & " SET Pretest_Depth_TVDSS =" & cu.storeY("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
                        sSql = sSql & " WHERE WPDAuto = " & SqlChar(sRecID)
                        RWEB_Open
                        cnRweb.Execute sSql
                        RWEB_Close
                        bChangedPressurePoint = True
                     End If
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " Suite: " & ors.fields("Suite").Value & " Run: " & ors.fields("Run_Number").Value & " - Pretest Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
               'Add the point to list to check against Pressure Views
               '------------------------------------------------------
               If bChangedPressurePoint Then
                  If (colPressurePoint Is Nothing) Then
                     Set colPressurePoint = New Collection
                  End If
                  colPressurePoint.Add sRecID
               End If
            End If
            
            If Not IsNull(ors.fields("Programmed_Depth_MD").Value) Then
               dblMD = cu.getX("Wireline_Pressure_Data_Table", "Programmed_Depth_MD", ors.fields("Programmed_Depth_MD").Value)
               Set oNewPoint = InterpolatePoint(dblMD, sSurveyID, True)
               If g_InterpolateError = "" Then
                  If Not (oNewPoint Is Nothing) Then
                     sSql = "UPDATE Wireline_Pressure_Data_Table"
                     sSql = sSql & " SET Programmed_depth_TVDSS =" & cu.storeY("Wireline_Pressure_Data_Table", "Programmed_depth_TVDSS", oNewPoint.TrueVerticalDepth - dblRigRT)
                     sSql = sSql & " WHERE WPDAuto = " & SqlChar(sRecID)
                     RWEB_Open
                     cnRweb.Execute sSql
                     RWEB_Close
                  End If
               Else
                  If g_InterpolateError = "FATAL" Then
                     GoTo exit_sub
                  End If
                  sErrTxt = sErrTxt & sSection & " Suite: " & ors.fields("Suite").Value & " Run: " & ors.fields("Run_Number").Value & " - Programmed Depth: " & Format$(dblMD, "0.00") & " (" & cu.Label & ")" & " " & g_InterpolateError & vbCrLf
               End If
            
            End If
            
            ors.MoveNext
         Loop
      End If
   
      'Find gradients associated with changed points
      If Not (colPressurePoint Is Nothing) Then
         If colPressurePoint.Count > 0 Then
            Set colGradientID = New Collection
            
            For lVar = 1 To colPressurePoint.Count
               sSql = "SELECT WLPView_GradientPoints.PVGAuto "
               sSql = sSql & " FROM WLPView_GradientPoints,WLPView_Gradient "
               sSql = sSql & " WHERE SUBSTRING(PointID,2,38)=" & SqlChar(colPressurePoint(lVar))
               sSql = sSql & " AND WLPView_Gradient.PVGAuto=WLPView_GradientPoints.PVGAuto "
               sSql = sSql & " AND KeepWithData<>0 "
               
               Set ors = New ADODB.Recordset
               RWEB_Open
               ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
               Set ors.ActiveConnection = Nothing
               RWEB_Close
               
               If ors.State = adStateOpen Then
                  Do While Not ors.EOF
                     
                     On Error Resume Next
                     colGradientID.Add ors.fields("PVGAuto").Value, ors.fields("PVGAuto").Value
                     If Err.Number <> 0 Then
                        If Err.Number <> 457 Then  'Element already exists
                           lErr = Err.Number
                           
                           On Error GoTo err_handler
                           Err.Raise lErr
                           
                        End If
                     End If
                     On Error GoTo err_handler
                     
                     ors.MoveNext
                  Loop
               End If
            Next
         End If
      End If
      
      
      'Gradients affected
      If Not (colGradientID Is Nothing) Then
         'WHERE KeepWithData <> 0
         If colGradientID.Count > 0 Then
            For lVar = 1 To colGradientID.Count
               
               'Get all points for gradient
               sSql = "SELECT PVGPAuto,Xcor,Ycor,PointID,WLPView.PVAuto,WLPView.SeriesGroup"
               sSql = sSql & " FROM WLPView_GradientPoints,WLPView_Gradient,WLPView"
               sSql = sSql & " WHERE WLPView_Gradient.PVGAuto=" & SqlChar(colGradientID(lVar))
               sSql = sSql & " AND WLPView_GradientPoints.PVGAuto = WLPView_Gradient.PVGAuto"
               sSql = sSql & " AND WLPView.PVAuto = WLPView_Gradient.PVAuto"
               
ReDim GradPointArr(0, 5)


               Set ors = New ADODB.Recordset
               RWEB_Open
               ors.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
               nPoints = 0
               ReDim GradPointArr(5, 0)
               If ors.State = adStateOpen Then
                  If Not ors.EOF Then
                     sTheView = ors.fields("PVAuto").Value
                     lTheGrouping = ors.fields("SeriesGroup").Value  '0-Well,1-Suite,2-Suite,3-Run
                  End If
                  
                  Do While Not ors.EOF
                     nPoints = nPoints + 1
                     ReDim Preserve GradPointArr(5, nPoints)
                     GradPointArr(1, nPoints) = ors.fields("PVGPAuto").Value
                     GradPointArr(2, nPoints) = CStr(cu.getX("Wireline_Pressure_Gradient_Table", "PressureStart", ors.fields("Xcor").Value))
                     GradPointArr(3, nPoints) = CStr(cu.getX("Wireline_Pressure_Gradient_Table", "DepthStart", ors.fields("Ycor").Value))
                     GradPointArr(4, nPoints) = ors.fields("PointID").Value
                     GradPointArr(5, nPoints) = CStr(0) 'Changed Flag
                     ors.MoveNext
                  Loop
               End If
               
               'Recalc the line
               If nPoints > 0 Then
                  ReDim XArr(nPoints - 1)
                  ReDim yArr(nPoints - 1)
                  ReDim XArrSI(nPoints - 1)
                  ReDim yArrSI(nPoints - 1)
                  For lPoints = 1 To nPoints
                     If Left$(GradPointArr(4, lPoints), 1) = "H" Then
                        sSql = "SELECT Pretest_Depth_TVDSS,Hydrostatic_After_psia"
                     Else
                        sSql = "SELECT Pretest_Depth_TVDSS,FSIP_psia"
                     End If
                     sSql = sSql & " FROM Wireline_Pressure_Data_Table "
                     sSql = sSql & " WHERE WPDAuto=" & SqlChar(Mid$(GradPointArr(4, lPoints), 2))
                     
                     Set ors = New ADODB.Recordset
                     RWEB_Open
                     ors.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
                     
                     If ors.State = adStateOpen Then
                        If Not ors.EOF Then
                           XArrSI(lPoints - 1) = ors.fields(1).Value
                           yArrSI(lPoints - 1) = ors.fields(0).Value
                           XArr(lPoints - 1) = cu.getX("Wireline_Pressure_Data_Table", "FSIP_psia", ors.fields(1).Value)
                           yArr(lPoints - 1) = cu.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", ors.fields(0).Value)
                           
                           'Resolve X/Y shift from Series
                           dblShiftX = 0
                           dblShiftY = 0
                           dblShiftXSI = 0
                           dblShiftYSI = 0
                           
                           sItemID = Mid$(GradPointArr(4, lPoints), 2)
                           sSql = ""
                           Select Case lTheGrouping
                              Case 0:  'Well
                                 sSql = "SELECT WellID,WPDAuto"
                                 sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table,tblSideTrack"
                                 sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                 sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                 sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                 sSql = sSql & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                              Case 1:  'Hole
                                 sSql = "SELECT HoleID,WPDAuto"
                                 sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table,Wireline_Header_Table" ',tblSideTrack"
                                 sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                 sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                 sSql = sSql & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                 'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                              Case 2:  'Suite
                                 sSql = "SELECT WHAuto,WPDAuto"
                                 sSql = sSql & " FROM Wireline_Pressure_Data_Table,Wireline_Run_Table" ',Wireline_Header_Table,tblSideTrack"
                                 sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                 sSql = sSql & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                 'sSQL = sSQL & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                 'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                              Case 3:  'Run
                                 sSql = "SELECT WRAuto,WPDAuto"
                                 sSql = sSql & " FROM Wireline_Pressure_Data_Table" ',Wireline_Run_Table,Wireline_Header_Table,tblSideTrack"
                                 sSql = sSql & " WHERE WPDAuto = " & SqlChar(sItemID) '34B30096-4FEB-4967-95BA-03C73E5B2F84'--sThisItemID"
                                 'sSQL = sSQL & " AND Wireline_Pressure_Data_Table.WRAuto=Wireline_Run_Table.WRAuto"
                                 'sSQL = sSQL & " AND Wireline_Run_Table.WHAuto=Wireline_Header_Table.WHAuto"
                                 'sSQL = sSQL & " AND Wireline_Header_Table.HoleID=tblSidetrack.HoleID"
                           End Select
                           
                           Set oRSTemp = New ADODB.Recordset
                           oRSTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
                           Set oRSTemp.ActiveConnection = Nothing
                           sSeriesID = ""
                           If oRSTemp.State <> adStateClosed Then
                              If Not oRSTemp.EOF Then
                                 sSeriesID = Left$(GradPointArr(4, lPoints), 1) & oRSTemp.fields(0).Value
                              End If
                           End If
                           
                           If sSeriesID <> "" Then
                              sSql = "SELECT ShiftDepth,ShiftPressure "
                              sSql = sSql & " FROM WLPView_PlotSeries, WLPView_Plot"
                              sSql = sSql & " WHERE WLPView_PlotSeries.SeriesID=" & SqlChar(sSeriesID)
                              sSql = sSql & " AND WLPView_PlotSeries.PVPAuto=WLPView_Plot.PVPAuto"
                              sSql = sSql & " AND WLPView_Plot.PVAuto=" & SqlChar(sTheView)
                              Set oRSTemp = New ADODB.Recordset
                              oRSTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
                              Set oRSTemp.ActiveConnection = Nothing
                              If oRSTemp.State <> adStateClosed Then
                                 If Not oRSTemp.EOF Then
                                    dblShiftX = oRSTemp.fields("ShiftPressure").Value
                                    dblShiftY = oRSTemp.fields("ShiftDepth").Value
                                    
                                    dblShiftXSI = dblShiftX
                                    dblShiftYSI = dblShiftY
                                    
                                    dblShiftX = cu.getX("Wireline_Pressure_Gradient_Table", "PressureStart", dblShiftX)
                                    dblShiftY = cu.getX("Wireline_Pressure_Gradient_Table", "DepthStart", dblShiftY)
                                 End If
                              End If
                           End If
                                 
                           'Apply X/Y Shift
                           XArr(lPoints - 1) = XArr(lPoints - 1) + dblShiftX
                           yArr(lPoints - 1) = yArr(lPoints - 1) + dblShiftY
                                 
                           XArrSI(lPoints - 1) = XArrSI(lPoints - 1) + dblShiftXSI
                           yArrSI(lPoints - 1) = yArrSI(lPoints - 1) + dblShiftYSI
                                 
                        End If
                        
                        dblVar = XArr(lPoints - 1)
                        
                        If lPoints = 1 Then
                           dblMinX = dblVar
                           dblMaxX = dblMinX
                           dblMinY = yArr(0)
                           dblMaxY = dblMinY
                        Else
                           If dblMinX > dblVar Then
                              dblMinX = dblVar
                              dblMinY = yArr(lPoints - 1)
                           End If
                           If dblMaxX < dblVar Then
                              dblMaxX = dblVar
                              dblMaxY = yArr(lPoints - 1)
                           End If
                        
                           If dblVar = dblMaxX Then
                              If dblMinY > yArr(lPoints - 1) Then
                                 dblMinY = yArr(lPoints - 1)
                              End If
                              If dblMaxY < yArr(lPoints - 1) Then
                                 dblMaxY = yArr(lPoints - 1)
                              End If
                           End If
                        End If
                     End If
                  
                     If Format(XArr(lPoints - 1), "0.000000") <> Format(CDbl(GradPointArr(2, lPoints)), "0.000000") Then
                        GradPointArr(2, lPoints) = CStr(XArr(lPoints - 1))
                        GradPointArr(5, lPoints) = CStr(1)  'Changed
                     End If
                  
                     If Format(yArr(lPoints - 1), "0.000000") <> Format(CDbl(GradPointArr(3, lPoints)), "0.000000") Then
                        GradPointArr(3, lPoints) = CStr(yArr(lPoints - 1))
                        GradPointArr(5, lPoints) = CStr(1)  'Changed
                     End If
                  
                     '
                  
                  
                  Next
               
                  LinRegsngArr_RSQR XArr, yArr, dblSlope, dblYSection, dblRSquared
                  LinRegsngArr_RSQR XArrSI, yArrSI, dblSlopeSI, dblYSectionSI, dblRSquaredSI
               
                  dblGradient = 0
                  If dblSlope <> 0 Then
   '                        'sSlope = Format((1 / sngSlope), "0.000")
                     dblGradient = 1 / dblSlope
                  'Else
                  '   sSlope = Format(0, "0.000")
                  End If
   
                  dblGradientSI = 0
                  If dblSlopeSI <> 0 Then
                     dblGradientSI = 1 / dblSlopeSI
                  End If
   
                  dblNewPressureStart = dblMinX
                  If dblSlope <> 0 Then
                     dblNewDepthStart = dblMinX * dblSlope + dblYSection  'sGradient
                  Else
                     dblNewDepthStart = dblMinY + dblYSection  'sGradient
                  End If
                        
                  If dblNewDepthStart > dblMinY Then
                     dblNewDepthStart = dblMinY
                     dblNewPressureStart = dblMinY - dblYSection
                     If dblSlope <> 0 Then
                        dblNewPressureStart = dblNewPressureStart / dblSlope
                     End If
                  End If
                        
                  dblNewPressureEnd = dblMaxX
                  If dblSlope <> 0 Then
                     dblNewDepthEnd = dblMaxX * dblSlope + dblYSection  'sGradient
                  Else
                     dblNewDepthEnd = dblMaxY + dblYSection  'sGradient
                  End If
               
               
                  sSql = "SELECT * "
                  sSql = sSql & " FROM WLPView_Gradient "
                  sSql = sSql & " WHERE PVGAuto=" & SqlChar(colGradientID(lVar))
                  Set oRSGradient = New ADODB.Recordset
                  RWEB_Open
                  oRSGradient.open sSql, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
                  Set oRSGradient.ActiveConnection = Nothing
                  RWEB_Close
                  
                  bGradientChanged = False
                  
                  If oRSGradient.State <> adStateClosed Then
                     'PVAuto
                     dblNewDepthStart = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", dblNewDepthStart)
                     If oRSGradient.fields("DepthStart").Value <> dblNewDepthStart Then
                        oRSGradient.fields("DepthStart").Value = dblNewDepthStart
                        bGradientChanged = True
                     End If
                  
                     dblNewDepthEnd = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthEnd", dblNewDepthEnd)
                     If oRSGradient.fields("DepthEnd").Value <> dblNewDepthEnd Then
                        oRSGradient.fields("DepthEnd").Value = dblNewDepthEnd
                        bGradientChanged = True
                     End If
                  
                     dblNewPressureStart = cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", dblNewPressureStart)
                     If oRSGradient.fields("PressureStart").Value <> dblNewPressureStart Then
                        oRSGradient.fields("PressureStart").Value = dblNewPressureStart
                        bGradientChanged = True
                     End If
                  
                     dblNewPressureEnd = cu.storeY("Wireline_Pressure_Gradient_Table", "PressureEnd", dblNewPressureEnd)
                     If oRSGradient.fields("PressureEnd").Value <> dblNewPressureEnd Then
                        oRSGradient.fields("PressureEnd").Value = dblNewPressureEnd
                        bGradientChanged = True
                     End If
                  
                     dblGradient = cu.storeY("Wireline_Pressure_Gradient_Table", "Gradient", dblGradient)
                     
                     'This has been calculated using SI units so leave as-is
                     'dblGradientSI = cu.storeY("Wireline_Pressure_Gradient_Table", "Gradient", dblGradientSI)
                     
                     If oRSGradient.fields("Gradient").Value <> dblGradientSI Then
                        oRSGradient.fields("Gradient").Value = dblGradientSI
                        
                        oRSGradient.fields("Caption").Value = Format$(cu.getX("Wireline_Pressure_Gradient_Table", "Gradient", dblGradientSI), "0.000") & " " & cu.Label("Wireline_Pressure_Gradient_Table", "Gradient")
                        bGradientChanged = True
                     End If
                  
                     If oRSGradient.fields("RSquare").Value <> dblRSquared Then
                        oRSGradient.fields("RSquare").Value = dblRSquared
                        bGradientChanged = True
                     End If
                  
                     dblYSection = cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", dblYSection)
                     If oRSGradient.fields("YSection").Value <> dblYSection Then
                        oRSGradient.fields("YSection").Value = dblYSection
                        bGradientChanged = True
                     End If
                  
                     dblSlope = cu.storeY("Wireline_Pressure_Gradient_Table", "Gradient", dblSlope)
                     If oRSGradient.fields("Slope").Value <> dblSlope Then
                        oRSGradient.fields("Slope").Value = dblSlope
                        bGradientChanged = True
                     End If
                  
                  End If
                  
                  If bGradientChanged Then
                     'Flag View as changed
                     If (colViewID Is Nothing) Then
                        Set colViewID = New Collection
                     End If
                     On Error Resume Next
                     colViewID.Add oRSGradient.fields("PVAuto").Value, oRSGradient.fields("PVAuto").Value
                     If Err.Number <> 0 Then
                        If Err.Number <> 457 Then  'Element already exists
                           lErr = Err.Number
                           
                           On Error GoTo err_handler
                           Err.Raise lErr
                        End If
                     End If
                     On Error GoTo err_handler
                     
                     RWEB_Open
                     Set oRSGradient.ActiveConnection = cnRweb
                     oRSGradient.UpdateBatch
                     Set oRSGradient.ActiveConnection = Nothing
                     RWEB_Close
                  End If
                  
                  'Update the contained points
                  For lPoints = 1 To nPoints
                     If GradPointArr(5, lPoints) <> "0" Then
                        sSql = "UPDATE WLPView_GradientPoints"
                        sSql = sSql & " SET XCor=" & cu.storeY("Wireline_Pressure_Gradient_Table", "PressureStart", GradPointArr(2, lPoints))
                        sSql = sSql & "    ,YCor=" & cu.storeY("Wireline_Pressure_Gradient_Table", "DepthStart", GradPointArr(3, lPoints))
                        sSql = sSql & " WHERE PVGPAuto=" & SqlChar(GradPointArr(1, lPoints))
                        RWEB_Open
                        cnRweb.Execute sSql
                        RWEB_Close
                     End If
                  Next
                  'xxxxxx
               End If   'nPoints>0
            Next
            
            'Update the Views
            If Not (colViewID Is Nothing) Then
             For lVar = 1 To colViewID.Count
               dblMinX = 0
               dblMinY = 0
               
               'Select View Zoom details
               sSql = "SELECT AxisMin"
               sSql = sSql & " FROM WLPView_Plot,WLPView_PlotAxis"
               sSql = sSql & " WHERE WLPView_Plot.PVAuto=" & SqlChar(colViewID(lVar))
               sSql = sSql & " AND   WLPView_PlotAxis.PVAxAuto=WLPView_Plot.XAxisID "
               Set ors = New ADODB.Recordset
               RWEB_Open
               ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
               If ors.State <> adStateClosed Then
                  If Not ors.EOF Then
                     If Not IsNull(ors.fields(0).Value) Then
                        dblMinX = ors.fields(0).Value
                     End If
                  End If
               End If
               
               sSql = "SELECT AxisMin"
               sSql = sSql & " FROM WLPView_Plot,WLPView_PlotAxis"
               sSql = sSql & " WHERE WLPView_Plot.PVAuto=" & SqlChar(colViewID(lVar))
               sSql = sSql & " AND   WLPView_PlotAxis.PVAxAuto=WLPView_Plot.YAxisID "
               Set ors = New ADODB.Recordset
               RWEB_Open
               ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
               If ors.State <> adStateClosed Then
                  If Not ors.EOF Then
                     If Not IsNull(ors.fields(0).Value) Then
                        dblMinY = ors.fields(0).Value
                     End If
                  End If
               End If
               
               'Add TextObject
               sSql = "INSERT INTO WLPView_Text (PVTAuto,PVAuto,DepthStart,PressureStart, "
               sSql = sSql & " Caption,FontName,FontBold,FontColor,FontItalic, "
               sSql = sSql & " FontSize,FontStrikethru,FontUnderline, "
               sSql = sSql & " Visible,HasBorder,BackColor, "
               sSql = sSql & " BorderColor,Transparent "
               sSql = sSql & " ) "
               sSql = sSql & " VALUES ( "
               sSql = sSql & SqlChar(CreateGUID)            'PVTAuto
               sSql = sSql & "," & SqlChar(colViewID(lVar))    'PVAuto
               sSql = sSql & "," & dblMinY
               sSql = sSql & "," & dblMinX
               
               'Grab Well/Suite/Run
               '"View changed due to Global Update of TVD (Example Well, Suite 1, Run 1a) " & Format$(Now, "dd-Mmm-yyyy Hh:nn:ss") & " by Operations"
               sSql = sSql & "," & SqlChar("View changed due to Global Update of TVD " & Format$(Now, "dd-Mmm-yyyy Hh:nn:ss") & " by " & gUserName)
               sSql = sSql & "," & SqlChar("Arial")
               sSql = sSql & ",1" 'Bold=True
               sSql = sSql & "," & CStr(vbWhite)   'Text Color
               sSql = sSql & ",0" 'Italic=False
               sSql = sSql & ",8" 'FontSize
               sSql = sSql & ",0" 'Strikethru=False
               sSql = sSql & ",0" 'Underline=False
               sSql = sSql & ",1" 'Visible=True
               sSql = sSql & ",1" 'Border=true
               sSql = sSql & "," & CStr(vbRed) 'BackColor
               sSql = sSql & "," & CStr(vbRed) 'BorderColor
               sSql = sSql & ",0" 'Transparent=False
               sSql = sSql & ")"
               RWEB_Open
               cnRweb.Execute sSql
               RWEB_Close
               
               'Update the View changed details
               sSql = "UPDATE WLPView "
               sSql = sSql & " SET Modified=GETDATE() "
               sSql = sSql & " WHERE PVAuto=" & SqlChar(colViewID(lVar))
               RWEB_Open
               cnRweb.Execute sSql
               RWEB_Close
            
             Next
            End If
         End If
      End If
      
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".UpdateWirelinePressureData()"
   Resume exit_sub
Resume
   
End Sub
