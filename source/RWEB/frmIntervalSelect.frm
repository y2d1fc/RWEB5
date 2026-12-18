VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmIntervalSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Intervals"
   ClientHeight    =   6390
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11715
   Icon            =   "frmIntervalSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6390
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Select Report Intervals to add"
      Height          =   5835
      Left            =   90
      TabIndex        =   2
      Top             =   30
      Width           =   6255
      Begin MSComctlLib.ListView lvwIntervals 
         Height          =   5535
         Left            =   60
         TabIndex        =   3
         Top             =   210
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   9763
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   6150
      TabIndex        =   1
      Top             =   5940
      Width           =   1245
   End
   Begin VB.CommandButton btnAddSelected 
      Caption         =   "&Add Selected"
      Default         =   -1  'True
      Height          =   375
      Left            =   4560
      TabIndex        =   0
      Top             =   5940
      Width           =   1245
   End
End
Attribute VB_Name = "frmIntervalSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 51
Option Explicit

Private rs_Interval As ADODB.Recordset

Public MR_ReportID As String
Public bResult As Boolean
Public MR_Date As Date

'UOM conversion
Private cu As UOM
Private stbl As String
Private fld As ADODB.Field
Private X As Variant

  
Private Sub CheckForInterval()
    
'    On Error Resume Next
'    If rs_Interval.RecordCount = 0 Then
'        btnEdit.Enabled = False
'        btnDelete.Enabled = False
'    Else
'        btnEdit.Enabled = True
'        btnDelete.Enabled = bWriteOK
'    End If
Dim rsInterval As ADODB.Recordset
Dim rsGas As ADODB.Recordset
Dim bIsIntervalFound As Boolean
Dim dGasTopDepth As Double
Dim dGasBottomDepth As Double
Dim dTopDepth As Double
Dim dBottomDepth As Double
Dim sSQL As String

   On Error GoTo err_handler
   
   sSQL = "SELECT ITAuto, Top_Depth, Bottom_Depth "
   sSQL = sSQL & " FROM Interval_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(MR_ReportID)
   sSQL = sSQL & " ORDER BY Top_Depth"

   Set rsInterval = New ADODB.Recordset
   RWEB_Open
   rsInterval.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsInterval.ActiveConnection = Nothing
   RWEB_Close

   Do While Not rsInterval.EOF
      
      bIsIntervalFound = False
      
      dTopDepth = rsInterval.Fields("Top_Depth").Value
      dBottomDepth = rsInterval.Fields("Bottom_Depth").Value
      
      sSQL = "SELECT GAuto, Gas_Top_Depth, Gas_Bottom_Depth "
      sSQL = sSQL & " FROM Gas_Table "
      sSQL = sSQL & " WHERE MRAuto = " & SqlChar(MR_ReportID)
      sSQL = sSQL & " AND Gas_Type=" & SqlChar("BG")
      sSQL = sSQL & " ORDER BY Gas_Top_Depth"
   
      Set rsGas = New ADODB.Recordset
      RWEB_Open
      rsGas.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rsGas.ActiveConnection = Nothing
      RWEB_Close
      Do While Not rsGas.EOF
         dGasTopDepth = rsGas.Fields("Gas_Top_Depth").Value
         dGasBottomDepth = rsGas.Fields("Gas_Bottom_Depth").Value
         
         If (dTopDepth > (dGasTopDepth - 0.01)) And (dTopDepth < (dGasTopDepth + 0.01)) Then
            If (dBottomDepth > (dGasBottomDepth - 0.01)) And (dBottomDepth < (dGasBottomDepth + 0.01)) Then
               bIsIntervalFound = True
               Exit Do
            End If
         End If
         
         rsGas.MoveNext
      Loop
      
      'If Not bIsIntervalFound Then
         lvwIntervals.ListItems(rsInterval.Fields("ITAuto").Value).CHECKED = (Not bIsIntervalFound)
      'End If
      
      rsInterval.MoveNext
   Loop

exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".CheckForInterval()"
   Resume exit_sub
 Resume

End Sub


Private Sub btnCancel_Click()
   bResult = False
   Unload Me
End Sub

Private Sub btnAddSelected_Click()
Dim sSQL As String
Dim sRecID As String
Dim lMaxSeq As Long
Dim ors As ADODB.Recordset
Dim lVar As Long
Dim li As ListItem

   On Error GoTo err_handler
   
   sSQL = "SELECT MAX(Seq) FROM Gas_Table"
   sSQL = sSQL & " WHERE MRAuto=" & SqlChar(MR_ReportID)
   RWEB_Open
   Set ors = New ADODB.Recordset
   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State = adStateOpen Then
      If Not IsNull(ors.Fields(0).Value) Then
         lMaxSeq = ors.Fields(0).Value
      End If
   End If
   
   ReleaseObject ors
   
   For Each li In lvwIntervals.ListItems
      If li.CHECKED Then
         sRecID = CreateGUID
         
         sSQL = "INSERT INTO Gas_Table "
         sSQL = sSQL & "(GAuto,MRAuto,Seq,GDate,Gas_Top_Depth,Gas_Bottom_Depth,Gas_Type) "
         sSQL = sSQL & " VALUES ("
         sSQL = sSQL & SqlChar(sRecID)
         sSQL = sSQL & "," & SqlChar(MR_ReportID)
         
         lMaxSeq = lMaxSeq + 1
         sSQL = sSQL & "," & Format$(lMaxSeq, "0")
         sSQL = sSQL & "," & SqlChar(Format$(MR_Date, "dd-Mmm-yyyy"))
         sSQL = sSQL & "," & li.ListSubItems(1).Tag
         sSQL = sSQL & "," & li.ListSubItems(2).Tag
         sSQL = sSQL & "," & SqlChar("BG")
         
         sSQL = sSQL & ")"
         RWEB_Open
         cnRweb.Execute sSQL
      End If
   Next
   
exit_sub:
   RWEB_Close
   bResult = True
   Unload Me
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnAddSelected_Click()"
   Resume exit_sub
 Resume
        
End Sub


Private Sub Form_Load()

Dim i As Integer
Dim sSQL As String
Dim sCap As String
Dim liInterval As ListItem
Dim sBuf As String
Dim sglWidth As Single
Dim subItem As ListSubItem
Dim sTip As String

   On Error GoTo err_handler
    
   FontFormControls Me
   
   bResult = False
   
   'set units conversion object
   Set cu = frmMorningDate.cu
   stbl = "Interval_Table"

   Frame1.Caption = "Select Daily Report lithological intervals to add"
    
   'Datasource Initialisation
   sSQL = "SELECT ITAuto, Top_Depth, Bottom_Depth, ROP_Min, ROP_Max, ROP_Average, Comments "
   sSQL = sSQL & " FROM Interval_Table "
   sSQL = sSQL & " WHERE MRAuto = " & SqlChar(MR_ReportID)
   sSQL = sSQL & " ORDER BY Top_Depth"

   Set rs_Interval = New ADODB.Recordset
   RWEB_Open
   rs_Interval.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs_Interval.ActiveConnection = Nothing
   RWEB_Close
    
   lvwIntervals.View = lvwReport
   lvwIntervals.BorderStyle = ccNone
   lvwIntervals.Checkboxes = True
   lvwIntervals.AllowColumnReorder = False
   lvwIntervals.FullRowSelect = True
   lvwIntervals.LabelEdit = lvwManual
   lvwIntervals.HideSelection = False
    
   lvwIntervals.ColumnHeaders.Add , , ""
   lvwIntervals.ColumnHeaders.Add , , "Top Depth (" & cu.Label(stbl, "Top_Depth") & " MDRT)"
   lvwIntervals.ColumnHeaders.Add , , "Bottom Depth (" & cu.Label(stbl, "Bottom_Depth") & " MDRT)"
   lvwIntervals.ColumnHeaders.Add , , "ROP Min (" & cu.Label(stbl, "ROP_Min") & ")"
   lvwIntervals.ColumnHeaders.Add , , "ROP Max (" & cu.Label(stbl, "ROP_Max") & ")"
   lvwIntervals.ColumnHeaders.Add , , "ROP Ave (" & cu.Label(stbl, "ROP_Average") & ")"
   lvwIntervals.ColumnHeaders.Add , , "Comments"
    
   lvwIntervals.ColumnHeaders(1).Width = (Screen.TwipsPerPixelX * 18)
   lvwIntervals.ColumnHeaders(2).Alignment = lvwColumnRight   'Top Depth
   sglWidth = (TextWidth(lvwIntervals.ColumnHeaders(2).Text) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
   lvwIntervals.ColumnHeaders(2).Width = sglWidth + (Screen.TwipsPerPixelX * 12)
   
   lvwIntervals.ColumnHeaders(3).Alignment = lvwColumnRight   'Bottom Depth
   sglWidth = (TextWidth(lvwIntervals.ColumnHeaders(3).Text) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
   lvwIntervals.ColumnHeaders(3).Width = sglWidth + (Screen.TwipsPerPixelX * 12)
   
   lvwIntervals.ColumnHeaders(4).Alignment = lvwColumnRight   'ROP Min
   sglWidth = (TextWidth(lvwIntervals.ColumnHeaders(4).Text) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
   lvwIntervals.ColumnHeaders(4).Width = sglWidth + (Screen.TwipsPerPixelX * 12)
   
   lvwIntervals.ColumnHeaders(5).Alignment = lvwColumnRight   'ROP Max
   sglWidth = (TextWidth(lvwIntervals.ColumnHeaders(5).Text) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
   lvwIntervals.ColumnHeaders(5).Width = sglWidth + (Screen.TwipsPerPixelX * 12)
   
   lvwIntervals.ColumnHeaders(6).Alignment = lvwColumnRight   'ROP Ave
   sglWidth = (TextWidth(lvwIntervals.ColumnHeaders(6).Text) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
   lvwIntervals.ColumnHeaders(6).Width = sglWidth + (Screen.TwipsPerPixelX * 12)
   
   lvwIntervals.ColumnHeaders(7).Alignment = lvwColumnLeft    'Comments
   lvwIntervals.ColumnHeaders(7).Width = lvwIntervals.ColumnHeaders(2).Width * 3
    
   'Add blank one to the end
   lvwIntervals.ColumnHeaders.Add , , ""
   lvwIntervals.ColumnHeaders(lvwIntervals.ColumnHeaders.Count).Width = (Screen.TwipsPerPixelX * 6)
      
   sTip = "Click the check box item to toggle selection"
   
   Do While Not rs_Interval.EOF
      Set liInterval = lvwIntervals.ListItems.Add(, rs_Interval.Fields("ITAuto").Value, "")
      liInterval.ToolTipText = sTip
      
      'Top Depth
      Set fld = rs_Interval.Fields("Top_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      sBuf = IIf(IsNull(X), "", Format$(X, "0.0"))
      Set subItem = liInterval.ListSubItems.Add(, , sBuf)
      subItem.Tag = Format$(fld.Value)
      
      'Bottom Depth
      Set fld = rs_Interval.Fields("Bottom_Depth")
      X = cu.getX(stbl, fld.Name, fld.Value)
      sBuf = IIf(IsNull(X), "", Format$(X, "0.0"))
      Set subItem = liInterval.ListSubItems.Add(, , sBuf)
      subItem.Tag = Format$(fld.Value)
      
      'ROP_Min
      Set fld = rs_Interval.Fields("ROP_Min")
      X = cu.getX(stbl, fld.Name, fld.Value)
      sBuf = IIf(IsNull(X), "", Format$(X, "0.00"))
      liInterval.ListSubItems.Add , , sBuf
      
      'ROP_Max
      Set fld = rs_Interval.Fields("ROP_Max")
      X = cu.getX(stbl, fld.Name, fld.Value)
      sBuf = IIf(IsNull(X), "", Format$(X, "0.00"))
      liInterval.ListSubItems.Add , , sBuf
      
      'ROP_Average
      Set fld = rs_Interval.Fields("ROP_Average")
      X = cu.getX(stbl, fld.Name, fld.Value)
      sBuf = IIf(IsNull(X), "", Format$(X, "0.00"))
      liInterval.ListSubItems.Add , , sBuf
      
      'Comments
      Set fld = rs_Interval.Fields("Comments")
      sBuf = IIf(IsNull(fld.Value), "", fld.Value)
      liInterval.ListSubItems.Add , , sBuf
      
      'Add tooltip
      For Each subItem In liInterval.ListSubItems
         subItem.ToolTipText = sTip
      Next
      
      rs_Interval.MoveNext
   Loop
   
   CheckForInterval
    
exit_sub:
   ReleaseObject rs_Interval.ActiveConnection
   RWEB_Close
   ShowStatus "Ready"
   Screen.MousePointer = vbDefault
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume Next 'exit_sub
 
End Sub


Private Sub Form_Resize()
   
   btnAddSelected.Top = Me.ScaleHeight - btnAddSelected.Height - (Screen.TwipsPerPixelY * 6)
   btnCancel.Top = btnAddSelected.Top
   
   btnAddSelected.Left = (Me.ScaleWidth / 2) - ((btnAddSelected.Width + btnCancel.Width + (Screen.TwipsPerPixelX * 8))) / 2
   btnCancel.Left = btnAddSelected.Left + btnAddSelected.Width + (Screen.TwipsPerPixelX * 8)

   Frame1.Left = (Screen.TwipsPerPixelX * 6)
   Frame1.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 10)
   Frame1.Top = (Screen.TwipsPerPixelY * 4)
   Frame1.Height = btnAddSelected.Top - Frame1.Top - (Screen.TwipsPerPixelY * 6)
   
   lvwIntervals.Left = (Screen.TwipsPerPixelX * 6)
   lvwIntervals.Width = Frame1.Width - lvwIntervals.Left - (Screen.TwipsPerPixelX * 6)
   lvwIntervals.Top = (Screen.TwipsPerPixelY * 16)
   lvwIntervals.Height = Frame1.Height - lvwIntervals.Top - (Screen.TwipsPerPixelY * 6)
   
End Sub


Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
   If Not rs_Interval Is Nothing Then
      rs_Interval.Close
      Set rs_Interval = Nothing
   End If
  
End Sub

'Private Sub DoBatchUpdate()
'
'  On Error GoTo err_handler
'
'  If DataChanged Then
'    RWEB_Open
'    Set rs_Interval.ActiveConnection = cnRweb
'    rs_Interval.UpdateBatch
'    Set rs_Interval.ActiveConnection = Nothing
'    RWEB_Close
'    DataChanged = False
'  End If
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".DoBatchUpdate"
'  Resume exit_sub
'
'End Sub



Private Sub lvwIntervals_ItemCheck(ByVal Item As MSComctlLib.ListItem)
'Stop
End Sub
