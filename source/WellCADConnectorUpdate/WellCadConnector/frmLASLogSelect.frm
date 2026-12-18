VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmLASLogSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Curve Selection"
   ClientHeight    =   6450
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9495
   HelpContextID   =   75
   Icon            =   "frmLASLogSelect.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6450
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkConvertToTVD 
      Alignment       =   1  'Right Justify
      Caption         =   "Convert Depth to TVD Using R-WEB Definitive Survey"
      Height          =   225
      Left            =   3750
      TabIndex        =   5
      Top             =   600
      Width           =   4305
   End
   Begin VB.TextBox txtRTEDepth 
      DataField       =   "Rig RT above Datum"
      Height          =   315
      HelpContextID   =   550
      Left            =   1890
      TabIndex        =   4
      Tag             =   "Rig RT above Datum"
      Top             =   540
      Width           =   1305
   End
   Begin TrueOleDBGrid60.TDBGrid dbgLASCurve 
      Height          =   4305
      Left            =   60
      OleObjectBlob   =   "frmLASLogSelect.frx":000C
      TabIndex        =   2
      Top             =   1050
      Width           =   9375
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   6000
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3435
      TabIndex        =   0
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label lblInfo 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   120
      TabIndex        =   7
      Top             =   30
      Width           =   9075
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   9495
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BackStyle       =   0  'Transparent
      Caption         =   $"frmLASLogSelect.frx":3430
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   210
      TabIndex        =   6
      Top             =   5460
      Width           =   8925
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   495
      Left            =   60
      Top             =   5430
      Width           =   9405
   End
   Begin VB.Label lblRTEDepth 
      Caption         =   "RT Elevation"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   2265
   End
End
Attribute VB_Name = "frmLASLogSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 75

Option Explicit

Public AllOK As Boolean
Private m_PlotItems() As Integer
Private m_PlotItemNames() As String
Private strLASFile As String
Public RTElevation As Double
Public DepthUnit As String
Public LASVersion As Single
Public LASStepDir As Single
Public LASWrap As Boolean
Public LASDelim As String
Public ConvertToTVD As Boolean
Public CurveCount As Long

Private xLAS As XArrayDB

Private objConnection As ADODB.Connection
Private HoleId As String

'Location of depth log in the LAS file
Private intDepthLogIndex As Integer

Public Property Let Connection(ByVal Value As ADODB.Connection)
    Set objConnection = Value
End Property

Public Property Let SelectedHoleId(ByVal Value As String)
    HoleId = Value
End Property

Public Property Let LASFile(ByVal Value As String)

    
    strLASFile = Value
    
End Property

Private Property Get LASFile() As String
    LASFile = strLASFile
End Property

Private Sub CancelButton_Click()
   AllOK = False
   Unload Me
End Sub


Private Sub dbgLASCurve_SelChange(Cancel As Integer)
'   If dbgLASCurve.SelBookmarks.Count > 3 Then
'      Cancel = True
'      DoEvents
'      MsgBox "Maximum of 3 curves can be selected.", vbOKOnly, "Curve Selection"
'      Cancel = True
'   End If
End Sub

Private Sub Form_Load()
'Dim cu As PDSIUOM.UOM
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim X As Variant

'   FontFormControls Me

    Me.lblInfo.Caption = "Importing " + strLASFile
   OKButton.Enabled = False
   OKButton.Caption = "Select"
   
   AllOK = False
   ConvertToTVD = False
   
   sSQL = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date" ',Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSQL = sSQL & " FROM Dir_Survey_Hdr "
   'sSQL = sSQL & " WHERE Well_ID = '" & WellID & "'"
   sSQL = sSQL & " WHERE Hole_ID = '" & HoleId & "'"
   'If szSurveyID <> "" Then
   '   sSQL = sSQL & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   'Else
      sSQL = sSQL & " AND Definitive_Survey <> 0"
      sSQL = sSQL & " AND Definitive_Survey IS NOT NULL"
   'End If
   
'   Set rs = New ADODB.Recordset
'   RWEB_Open
'   rs.Open sSQL, cnRweb
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
    Set rs = SqlUtil.GetRecordset(objConnection, sSQL)
    
   If rs.State <> adStateOpen Then
      chkConvertToTVD.Enabled = False
   Else
      If rs.EOF And rs.BOF Then
         chkConvertToTVD.Enabled = False
      End If
   End If
   SqlUtil.DestroyRecordset rs
      
'   Set rs = New ADODB.Recordset
'   'RWEB_Open
   sSQL = "SELECT Rig_RT_above_Datum FROM Well_Table Inner Join tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID " _
       & " WHERE HoleID = " & SqlChar(HoleId)
'   'rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'   Set rs = SqlUtil.GetRecordset(objConnection, sSQL)
'   'rs_WDS.Properties("Update Criteria") = adCriteriaKey
'   If rs.RecordCount = 0 Then
'       MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
'       Exit Sub
'   End If
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'   Set cu = New PDSIUOM.UOM
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load cu.ConnectionString, Cur_DisplayUnit
'
    Set rs = SqlUtil.GetRecordset(objConnection, sSQL)

    X = UnitUtil.ToCurrentUnitSystem("Well_Table", rs.Fields("Rig_RT_above_Datum"), "Rig_RT_above_Datum")
  ' X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.Fields("Rig_RT_above_Datum"))
   'lblRTEDepth.Caption = lblRTEDepth.Caption & " (" & cu.Label & ")"
   lblRTEDepth.Caption = lblRTEDepth.Caption & " (" & UnitUtil.GetCurrentUnit("Well_Table", "Rig_RT_above_Datum") & ")"
   If IsNull(X) Then
        txtRTEDepth.Text = ""
    Else
        txtRTEDepth.Text = IIf(IsNull(X), "", Format(X, "#.00"))
   End If
   SqlUtil.DestroyRecordset rs
  ' ReleaseObject cu
   
'   PlotItem = 2
   
   ProcessLASFile

exit_sub:
SqlUtil.DestroyRecordset rs
'   ReleaseObject rs
'   ReleaseObject cu
'   RWEB_Close
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub

End Sub


Private Sub OKButton_Click()
Dim lVar As Long

   If dbgLASCurve.SelBookmarks.Count > 0 Then
      ReDim m_PlotItems(dbgLASCurve.SelBookmarks.Count - 1)
      ReDim m_PlotItemNames(dbgLASCurve.SelBookmarks.Count - 1)
      
      For lVar = 0 To dbgLASCurve.SelBookmarks.Count - 1
         m_PlotItems(lVar) = dbgLASCurve.SelBookmarks(lVar)
         m_PlotItemNames(lVar) = xLAS.Value(m_PlotItems(lVar), 0)  'dbgLASCurve.SelBookmarks(0)
         
         If intDepthLogIndex >= 0 And m_PlotItems(lVar) >= intDepthLogIndex Then 'Since depth log is not shown in the grid then the actual index is actually greater than
            m_PlotItems(lVar) = m_PlotItems(lVar) + 1
         End If
      Next
   Else
      MsgBox "No curve selected", vbOKOnly, "Curve Selection"
      Exit Sub
   End If
'   PlotItem = dbgLASCurve.RowBookmark(dbgLASCurve.row) 'dbgLASCurve.row + 1
'   'PlotItem = dbgLASCurve.RowTop
'   PlotItemName = xLAS.Value(PlotItem, 0)
   
   RTElevation = txtRTEDepth.Text
   DepthUnit = xLAS.Value(0, 1)     'Depth Unit
   
   ConvertToTVD = (chkConvertToTVD.Value = vbChecked)
   CurveCount = xLAS.Count(1)
   
   AllOK = True
   Unload Me
End Sub


Private Sub ProcessLASFile()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean
Dim bInWell As Boolean

Dim sTxt As String
Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer


Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
'Dim frmLASSelect As frmLASLogSelect
Dim CurveMNEM() As String
Dim CurveUNIT() As String
Dim CurveAPI() As String
Dim CurveDesc() As String
Dim nElements As Long
Dim sParamKey As String
Dim sParamValue

   ReDim CurveMNEM(0)
   ReDim CurveUNIT(0)
   ReDim CurveAPI(0)
   ReDim CurveDesc(0)
   
   LASVersion = 0
   LASDelim = ""
   LASStepDir = 0
   
   nElements = 0
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(LASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   intDepthLogIndex = -1
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then    'Ascii Log Data Section
            bInAsciiLog = True
            bInVersion = False
            bInWell = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~V" Then    'Version
            bInVersion = True
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~W" Then    'Well Information
            bInWell = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~P" Then    'Parameters
            bInParameter = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~C" Then    'Curve Information
            bInCurve = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
            If Not bInComment Then
'               Debug.Print sTxt
               iStart = 1
               iOfs = InStr(iStart, sTxt, ".")
               If iOfs > 0 Then
                  sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  sTxt = Mid$(sTxt, iOfs + 1)
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ":")
                  If iOfs > 0 Then
                     sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  Else
                     sParamValue = Trim$(sTxt)
                  End If
                  
                  If UCase(sParamKey) = "VERS" Then
                     On Error Resume Next
                     LASVersion = Val(sParamValue)
                     On Error GoTo 0
                  End If
                  
                  If UCase(sParamKey) = "WRAP" Then
                     On Error Resume Next
                     LASWrap = (UCase(sParamValue) = "YES")
                     On Error GoTo 0
                  End If
                  
                  If UCase(sParamKey) = "DLM" Then
                     On Error Resume Next
                     LASDelim = sParamValue
                     On Error GoTo 0
                  End If
               End If
            End If
         End If
         
         If bInWell Then
            If Not bInComment Then
'               Debug.Print sTxt
               iStart = 1
               iOfs = InStr(iStart, sTxt, ".")
               If iOfs > 0 Then
                  sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  sTxt = Mid$(sTxt, iOfs + 3)
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ":")
                  If iOfs > 0 Then
                     sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  Else
                     sParamValue = Trim$(sTxt)
                  End If
                  
                  If UCase(sParamKey) = "STEP" Then
                     On Error Resume Next
                     LASStepDir = Val(sParamValue)
                     On Error GoTo 0
                  End If
               End If
            End If
         End If
         
         If bInParameter Then
            If Not bInComment Then
'               Debug.Print sTxt
            End If
         End If
         
         If bInCurve Then
            If Not bInComment Then
'               Debug.Print sTxt
               
               
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     nElements = nElements + 1
                     ReDim Preserve CurveMNEM(nElements)
                     ReDim Preserve CurveUNIT(nElements)
                     ReDim Preserve CurveAPI(nElements)
                     ReDim Preserve CurveDesc(nElements)
                     
                     CurveMNEM(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     If Trim$(CurveMNEM(nElements)) = "DEPT" Then
                        intDepthLogIndex = nElements
                     End If
                     
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     If Left$(sTxt, 1) <> "" Then
                        iStart = 1
                        iOfs = InStr(iStart, sTxt, " ")
                        If iOfs > 0 Then
                           CurveUNIT(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                           sTxt = Mid$(sTxt, iOfs + 1)
                        End If
                     End If
                     
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        CurveDesc(nElements) = Trim$(Mid$(sTxt, iOfs + 1))
                     End If
                  End If
               
            End If
         End If
         
         If bInAsciiLog Then
            Exit Do
         End If
      Else
'         Debug.Print sTxt
      End If
   
   Loop

   If LASVersion = 2 Or LASVersion = 3 Then
      If nElements > 0 Then
         
         'We don't show Depth log in the log selection
         Dim intDataGridRows As Integer
         intDataGridRows = IIf(intDepthLogIndex >= 0, nElements - 1, nElements)
        
         If intDataGridRows > 0 Then
            Set xLAS = New XArrayDB
            xLAS.ReDim 0, intDataGridRows - 1, 0, 3
            
            Dim intIndex As Integer
            intIndex = 1
            For iLoop = 1 To nElements
                If Trim$(CurveMNEM(iLoop)) <> "DEPT" Then
                    xLAS.Value(intIndex - 1, 0) = CurveMNEM(iLoop)
                    xLAS.Value(intIndex - 1, 1) = CurveUNIT(iLoop)
                    xLAS.Value(intIndex - 1, 2) = CurveAPI(iLoop)
                    xLAS.Value(intIndex - 1, 3) = CurveDesc(iLoop)
                    intIndex = intIndex + 1
               End If
            Next
            
            dbgLASCurve.Array = xLAS
            dbgLASCurve.ReBind
         
            OKButton.Enabled = True
         End If
      End If
   Else
      MsgBox "Unrecognized LAS file format.", vbCritical
   End If
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtRTEDepth_Validate(Cancel As Boolean)
   If Not IsNumeric(txtRTEDepth.Text) Then
      MsgBox "Expected a number", vbOKOnly, "Input Error"
      Cancel = True
   End If
End Sub

Public Property Get PlotItems() As Variant
   PlotItems = m_PlotItems
End Property

Public Property Get PlotItemNames() As Variant
   PlotItemNames = m_PlotItemNames
End Property

'Public Property Let PlotItem(ByVal vNewValue As Variant)'
'
'End Property
