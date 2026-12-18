VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmImportData2 
   Caption         =   "Import Document"
   ClientHeight    =   8160
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   Icon            =   "frmImportData2.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8160
   ScaleWidth      =   11475
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdUpdateSummary 
      Caption         =   "Update Summary"
      Height          =   375
      Left            =   8400
      TabIndex        =   25
      Top             =   6840
      Width           =   1455
   End
   Begin VB.CommandButton cmdCommit 
      Caption         =   "Commit..."
      Height          =   375
      Left            =   8400
      MaskColor       =   &H8000000F&
      TabIndex        =   24
      Top             =   6360
      Width           =   1455
   End
   Begin TrueOleDBGrid80.TDBGrid tdbgLithologies 
      Bindings        =   "frmImportData2.frx":0442
      Height          =   1335
      Left            =   120
      OleObjectBlob   =   "frmImportData2.frx":0461
      TabIndex        =   23
      Top             =   4800
      Width           =   11175
   End
   Begin TrueOleDBGrid80.TDBGrid tdbgIntervalGrid 
      Bindings        =   "frmImportData2.frx":2C99
      Height          =   2295
      Left            =   120
      OleObjectBlob   =   "frmImportData2.frx":2CB6
      TabIndex        =   22
      Top             =   2400
      Width           =   11175
   End
   Begin MSComctlLib.ProgressBar pgbProgress1 
      Height          =   255
      Left            =   240
      TabIndex        =   21
      Top             =   7800
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "Import Data..."
      Height          =   375
      Left            =   9960
      TabIndex        =   19
      Top             =   6840
      Width           =   1335
   End
   Begin VB.TextBox txtLithColumn 
      Height          =   285
      Left            =   2280
      TabIndex        =   18
      Text            =   "txtLithColumn"
      Top             =   6960
      Width           =   1815
   End
   Begin VB.CommandButton cmdAnalyse 
      Caption         =   "Analyse..."
      Height          =   375
      Left            =   9960
      TabIndex        =   16
      Top             =   6360
      Width           =   1335
   End
   Begin VB.TextBox txtRemarksColumn 
      Height          =   285
      Left            =   6480
      TabIndex        =   15
      Text            =   "txtRemarksColumn"
      Top             =   7320
      Width           =   1815
   End
   Begin VB.TextBox txtFluorColumn 
      Height          =   285
      Left            =   6480
      TabIndex        =   14
      Text            =   "txtFluorColumn"
      Top             =   6960
      Width           =   1815
   End
   Begin VB.TextBox txtDescColumn 
      Height          =   285
      Left            =   6480
      TabIndex        =   13
      Text            =   "txtDescColumn"
      Top             =   6600
      Width           =   1815
   End
   Begin VB.TextBox txtLithPCColumn 
      Height          =   285
      Left            =   2280
      TabIndex        =   12
      Text            =   "txtLithPCColumn"
      Top             =   7320
      Width           =   1815
   End
   Begin VB.TextBox txtDepthInt 
      Height          =   285
      Left            =   2280
      TabIndex        =   11
      Text            =   "Depth Interval Column"
      Top             =   6600
      Width           =   1815
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   9960
      TabIndex        =   1
      Top             =   7320
      Width           =   1335
   End
   Begin VB.Label lblResult 
      Caption         =   "Label1"
      Height          =   255
      Left            =   4560
      TabIndex        =   20
      Top             =   6360
      Width           =   3735
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Lith Column  = "
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   17
      Top             =   7080
      Width           =   1995
   End
   Begin VB.Label lblRows 
      Caption         =   "Total Number or Rows"
      Height          =   255
      Left            =   2280
      TabIndex        =   10
      Top             =   6360
      Width           =   1935
   End
   Begin VB.Label lblColumns 
      Caption         =   "Number of Columns Answer"
      Height          =   255
      Left            =   2280
      TabIndex        =   9
      Top             =   6120
      Width           =   1815
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Remarks Column = "
      Height          =   255
      Index           =   6
      Left            =   4320
      TabIndex        =   8
      Top             =   7440
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Fluorescence Columns  = "
      Height          =   255
      Index           =   5
      Left            =   4320
      TabIndex        =   7
      Top             =   7080
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Descriptions Column = "
      Height          =   255
      Index           =   4
      Left            =   4320
      TabIndex        =   6
      Top             =   6720
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Lith % Column  = "
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   5
      Top             =   7440
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Depth Interval Column  = "
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   6720
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Rows = "
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   6360
      Width           =   1995
   End
   Begin VB.Label lblDocProp1 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Columns = "
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   6120
      Width           =   2000
   End
   Begin VB.OLE oleDocument1 
      AutoActivate    =   3  'Automatic
      Class           =   "Word.Document.8"
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11175
   End
End
Attribute VB_Name = "frmImportData2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim objDocument As Word.Document
Dim rsLitho_Dictionary As ADODB.Recordset
Private nCol As Integer
Private nRow As Integer
Private rsIntervalsNew As ADODB.Recordset
Private rsLithologiesNew As ADODB.Recordset
Dim Filenum

Private Sub cmdAnalyse_Click()
Set objDocument = oleDocument1.object
'oleDocument1.DoVerb -1
With objDocument
    nCol = .Tables(1).Columns.Count
    nRow = .Tables(1).Rows.Count
    lblColumns = nCol
    lblRows = nRow
End With
End Sub

Private Sub cmdClose_Click()
oleDocument1.Close
Set rsLithologiesNew = Nothing
Set rsIntervalsNew = Nothing
Set rsLitho_Dictionary = Nothing
Unload Me
End Sub

Private Sub cmdCommit_Click()
Dim sSQL As String
Dim rs_Cuttings As ADODB.Recordset
Dim rs_Lithologies As ADODB.Recordset
On Error GoTo err_handler
    'Get the recordset from the Cuttings Description Header Table
  sSQL = "SELECT CDAuto, HoleID, Int_Date, Sample_Interval," _
        & " Interval_Top_Depth, Interval_Bottom_Depth, Calcimetry_Ca," _
        & " Calcimetry_mg , QFT, Comments, Summary" _
        & " From Cuttings_Description_Header_Table" _
        & " WHERE (HoleID = " & SqlChar(HoleId) & ")" _
        & " ORDER BY Interval_Top_Depth"
  
  Set rs_Cuttings = New ADODB.Recordset
  rs_Cuttings.CursorLocation = adUseClient
  
  RWEB_Open
  rs_Cuttings.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Cuttings.Properties.Item("Update Criteria") = adCriteriaKey
  'Set rs_Cuttings.ActiveConnection = Nothing
  'RWEB_Close
  
  'rs_Cuttings("Seq").Properties("Optimize") = True
    'Get the recordset from the Cuttings Description Header Table
  sSQL = "SELECT CLAuto, CDAuto, Seq, Lithology, Lithology_pc," _
        & " Lithology_Qualifier, Descriptions, Fluorescence," _
        & " Fluorescence_PC , Use_for_Report" _
        & " From Cuttings_Lithology_Table" _
        & " ORDER BY Seq"
  
  Set rs_Lithologies = New ADODB.Recordset
  rs_Lithologies.CursorLocation = adUseClient
  
  'RWEB_Open
  rs_Lithologies.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  rs_Lithologies.Properties.Item("Update Criteria") = adCriteriaKey
  'Set rs_Lithologies.ActiveConnection = Nothing
  'RWEB_Close
        
  ' Check recordcount of Cuttings
  If rs_Cuttings.RecordCount = 0 Then
  Dim i As Integer
  Dim X As Integer
   i = MsgBox("New data will be appended to existing data.  Continue?", vbInformation + vbYesNo, "Import Cuttings")
    If i = vbYes Then
        pgbProgress1.Visible = True
        cnRweb.BeginTrans
        On Error GoTo update_error
        With rs_Cuttings
            rsIntervalsNew.MoveFirst
            X = rsIntervalsNew.RecordCount
            For i = 1 To X
                .AddNew
                .Fields![HoleId] = HoleId
                .Fields![CDAuto] = rsIntervalsNew.Fields![CDAuto]
                .Fields![Int_Date] = rsIntervalsNew.Fields![IntDate]
                .Fields![Sample_Interval] = rsIntervalsNew.Fields![Sample_Interval]
                .Fields![Interval_Top_Depth] = rsIntervalsNew.Fields![Interval_Top_Depth]
                .Fields![Interval_Bottom_Depth] = rsIntervalsNew.Fields![Interval_Bottom_Depth]
                .Fields![Calcimetry_Ca] = rsIntervalsNew.Fields![Calcimetry_Ca]
                .Fields![Calcimetry_mg] = rsIntervalsNew.Fields![Calcimetry_mg]
                .Fields![QFT] = rsIntervalsNew.Fields![QFT]
                .Fields![Comments] = rsIntervalsNew.Fields![Comments]
                .Fields![Summary] = rsIntervalsNew.Fields![Summary]
                .Update
                 rsLithologiesNew.Filter = "CDAuto = " & SqlChar(rsIntervalsNew.Fields("CDAuto").Value)
                 Do While Not rsLithologiesNew.EOF
                    With rs_Lithologies
                        .AddNew
                        .Fields![CDAuto] = rsLithologiesNew.Fields![CDAuto]
                        .Fields![Seq] = rsLithologiesNew.Fields![Seq]
                        .Fields![Lithology] = rsLithologiesNew.Fields![Lithology]
                        .Fields![Lithology_PC] = rsLithologiesNew.Fields![Lithology_PC]
                        .Fields![Lithology_Qualifier] = rsLithologiesNew.Fields![Lithology_Qualifier]
                        .Fields![Descriptions] = rsLithologiesNew.Fields![Descriptions]
                        .Fields![Fluorescence] = rsLithologiesNew.Fields![Fluorescence]
                        .Fields![Fluorescence_PC] = rsLithologiesNew.Fields![Fluorescence_PC]
                        .Fields![Use_for_report] = rsLithologiesNew.Fields![Use_for_report]
                        .Update
                        rsLithologiesNew.MoveNext
                    End With
                 Loop
                rsIntervalsNew.MoveNext
                pgbProgress1.Value = (i / X) * 100
            Next i
        End With
    End If
  End If
  pgbProgress1.Visible = False
  If rs_Cuttings.RecordCount = X Then
    rs_Cuttings.UpdateBatch
    rs_Lithologies.UpdateBatch
    cnRweb.CommitTrans
    MsgBox "Data committed to database successfully."
  End If
  Set rs_Cuttings = Nothing
  Set rs_Lithologies = Nothing
exit_sub:
  RWEB_Close
  Exit Sub

update_error:
  'An error Has occured so rollback trasaction
  cnRweb.RollbackTrans
  LogError Err.Number, Err.Description, Me.Name & ".cmdCommit"
  Resume exit_sub
err_handler:
  'An error Has occured so rollback trasaction
  LogError Err.Number, Err.Description, Me.Name & ".cmdCommit"
  Resume exit_sub

End Sub

Private Sub cmdImport_Click()
Dim sql1 As String
Dim sql2 As String
Dim N As Integer
Dim m As Integer
Dim topdepth As Double
Dim bottomdepth As Double
Dim Lithology As String
Dim Lithpc As Double
Dim Description As String
Dim Fluor As String
Dim Remarks As String
Dim sDepths As String
Dim sDepthTop As String
Dim sDepthBottom As String
Dim lDepthLength As Integer
Dim ncahr As Variant
Dim topstop As Boolean
Dim bottomStop As Boolean
Dim nCount As Integer
Dim Interval As Double
Dim CDAutoNumber As Variant
Dim LithSeq As Integer
Dim sSplit As Variant
Dim LithId As Long
Dim Unit As String
On Error GoTo err_handler
Unit = InputBox("Are depths in Feet or Meters?", "Units", "Feet")
If Unit <> "Feet" And Unit <> "Meters" Then
    MsgBox ("Please type Feet or Meters in Full and try again.")
    Exit Sub
End If
Screen.MousePointer = vbHourglass
pgbProgress1.Visible = True
pgbProgress1.Value = 0
nCount = 0
'Start with 2nd Row below the Header Row

For N = 2 To nRow
    sDepth = ""
    nChar = ""
    sDepthTop = ""
    sDepthBottom = ""
    topdepth = Empty
    bottomdepth = Empty
    topstop = False
    bottomStop = False
    For m = 1 To nCol
        With objDocument.Tables(1)
        Select Case m
            Case 1 'Depth Interval Column
                sDepth = Trim(.Cell(N, m))
                lDepthLength = Len(sDepth)
                If lDepthLength <= 4 Then
                    LithSeq = LithSeq + 1
                Else
                    LithSeq = 1
                End If
                For i = 1 To lDepthLength
                nChar = Mid(.Cell(N, m), i, 1)
                'If Asc(nchar) <> Chr(164) Or Asc(nchar) <> Chr(182) Or Asc(nchar) <> Chr(32) Then
                    If IsNumeric(nChar) Then
                        If Not topstop Then
                            sDepthTop = sDepthTop & nChar
                        End If
                    Else
                        If Asc(nChar) = 45 Or Asc(nChar) = 150 Then
                            If Unit = "Feet" Then
                                topdepth = CDbl(sDepthTop) / 3.28084
                            ElseIf Unit = "Meters" Then
                                topdepth = CDbl(sDepthTop)
                            End If
                            topstop = True
                            nCount = nCount + 1
                            With rsIntervalsNew
                                .AddNew
                                CDAutoNumber = CreateGUID
                                .Fields("CDAuto") = CDAutoNumber
                                .Fields("HoleId") = HoleId
                                .Fields("Intdate") = Date
                                .Fields("Interval_Top_Depth") = topdepth
                            End With
                        End If
                    End If
                    
                    If IsNumeric(nChar) Then
                        If topstop Then
                            sDepthBottom = sDepthBottom & nChar
                        End If
                    Else
                        If topstop Then
                            If Not bottomStop And i = lDepthLength Then
                                If Unit = "Feet" Then
                                    bottomdepth = CDbl(sDepthBottom) / 3.28084
                                ElseIf Unit = "Meters" Then
                                    bottomdepth = CDbl(sDepthBottom) / 3.28084
                                End If
                                bottomStop = True
                            With rsIntervalsNew
                                .Fields("Interval_Bottom_Depth") = bottomdepth
                                Interval = bottomdepth - topdepth
                                .Fields("Sample_Interval") = Interval
                            End With
                            End If
                        End If
                    End If
                Next i
                rsIntervalsNew.Update
            Case 2 'Lithology Column
            'Select the lithology and then search the Lithology table for the corresponding Code.
            'Code goes here
            rsLithologiesNew.AddNew
            rsLithologiesNew.Fields("CLAuto") = CreateGUID
            rsLithologiesNew.Fields("CDAuto") = CDAutoNumber
            rsLitho_Dictionary.Filter = "Litho_Type_Id = 4 or Litho_Type_Id = 40 OR Litho_Type_ID = 38"
            rsLitho_Dictionary.MoveFirst
            sDepth = StripString(Trim(.Cell(N, m)))
            If InStr(1, sDepth, " ", vbTextCompare) Then  'If a spacve exists then a qualifier is present
                sSplit = Split(sDepth, " ") ' Split out the qualifier, assume qual is first.
                sDepth = sSplit(0)
                rsLitho_Dictionary.Find "Long_Desc = " & SqlChar(sDepth), , adSearchForward, 1
                If rsLitho_Dictionary.EOF Then
                    MsgBox (sDepth & " Not found in Dictionary")
                    rsLithologiesNew.Fields("Seq") = LithSeq
                    rsLithologiesNew.Fields![Lithology_Qualifier] = Null
                Else
                    LithId = rsLitho_Dictionary.Fields("Litho_ID").Value
                    rsLithologiesNew.Fields("Seq") = LithSeq
                    rsLithologiesNew.Fields("Lithology_qualifier") = LithId
                End If
                sDepth = sSplit(1)
                rsLitho_Dictionary.Find "Long_Desc = " & SqlChar(sDepth), , adSearchForward, 1
                If rsLitho_Dictionary.EOF Then
                    MsgBox (sDepth & " Not found in Dictionary")
                    rsLithologiesNew.Fields("Lithology") = 682 '682 is 'No Lithology' code
                Else
                    LithId = rsLitho_Dictionary.Fields("Litho_ID").Value
                    rsLithologiesNew.Fields("Lithology") = LithId
                End If
            Else
                rsLitho_Dictionary.Find "Long_Desc = " & SqlChar(sDepth), , adSearchForward, 1
                If rsLitho_Dictionary.EOF Then
                    MsgBox (sDepth & " Not found in Dictionary")
                    rsLithologiesNew.Fields("Lithology") = 682
                Else
                    LithId = rsLitho_Dictionary.Fields("Litho_ID").Value
                    rsLithologiesNew.Fields("Seq") = LithSeq
                    rsLithologiesNew.Fields("Lithology") = LithId
                End If
            End If
            Case 3 ' Lithology percent
            'Select text and convert to Double. Check addition = 100%
                'rsLithologiesNew.EditMode = adEditAdd
                sDepth = StripString(Trim(.Cell(N, m)))
                'Dim Lithpc As Double
                If sDepth = "Tr" Or sDepth = "Trace" Or sDepth = "tr" Or sDepth = "trace" Then
                    Lithpc = 0.1
                Else
                    Lithpc = CDbl(sDepth)
                End If
                rsLithologiesNew.Fields("Lithology_pc") = Lithpc
            
            '
            '
            '
            '
            '
            Case 4 ' Select Description
            'Selects the Lithology Description text
                'rsLithologiesNew.EditMode = adEditAdd
                sDepth = StripString(Trim(.Cell(N, m)))
                rsLithologiesNew.Fields("Descriptions") = sDepth
            '
            '
            '
            '
            '
            Case 5 ' Select the Fluorescence Description, Try to ascertain percent fluor.
                'rsLithologiesNew.EditMode = adEditAdd
                sDepth = StripString(Trim(.Cell(N, m)))
                rsLithologiesNew.Fields("Fluorescence") = sDepth
                rsLithologiesNew.Fields("fluorescence_pc") = Val(sDepth)
            '
            '
            '
            '
            '
            Case 6 'Select remarks text.
                'rsLithologiesNew.EditMode = adEditAdd
                If LithSeq = 1 Then
                    sDepth = StripString(Trim(.Cell(N, m)))
                    rsIntervalsNew.Fields("Comments").Value = sDepth
                    rsIntervalsNew.Update
                End If
            '
            ''
            
            
        End Select
        End With
        'Debug.Print n & " " & m
    Next m
lblResult.Caption = "Row " & N & " " & topdepth & " - " & bottomdepth 'topdepth & " " & bottomdepth
pgbProgress1.Value = (N / nRow) * 100
rsIntervalsNew.Update
    'n = n + 1
Next N
Screen.MousePointer = vbDefault
pgbProgress1.Visible = False
tdbgIntervalGrid.Rebind
tdbgIntervalGrid.Refresh
tdbgLithologies.Rebind
tdbgLithologies.Refresh
exit_sub:
  Exit Sub
  
err_handler:
  
  LogError Err.Number, Err.Description, Me.Name & ".cmdImport"
  Resume Next 'exit_sub

End Sub

Private Sub cmdUpdateSummary_Click()
UpdateSummaryField
End Sub

Private Sub Form_Activate()
   If (Err) Then
        If Err = 30015 Then
            MsgBox "Not a valid object."
        Else
            MsgBox Error$
        End If
        Unload Me
    End If
    ' If no errors occur during open, activate the object.
    'oleDocument1.DoVerb -1
    cmdAnalyse_Click
End Sub

Private Sub Form_Load()
On Error GoTo err_handler
    oleDocument1.Class = "word.document.8"
    Screen.MousePointer = 11
    'oleDocument1.SourceDoc = frmImportData1.fname
    oleDocument1.CreateLink frmImportData1.fname
    If (Err) Then
        If Err = 30015 Then
            MsgBox "Not a valid object."
        Else
            MsgBox Error$
        End If
        Unload Me
    End If
    ' If no errors occur during open, activate the object.
    ' Display the hourglass mouse pointer.
    Screen.MousePointer = vbDefault
    pgbProgress1.Visible = False
    CreateRS
    tdbgIntervalGrid.DataSource = rsIntervalsNew
    tdbgIntervalGrid.Refresh
    tdbgLithologies.DataSource = rsLithologiesNew
    tdbgLithologies.Refresh
    SetLitho_Dictionary rsLitho_Dictionary
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form.Load"
  Resume exit_sub

End Sub

Private Sub CreateRS()
   Set rsIntervalsNew = New ADODB.Recordset
   Set rsLithologiesNew = New ADODB.Recordset
    'Create the Recordsets for data entry.
   With rsIntervalsNew
      ' Set CustomerID as the primary key.
      .Fields.Append "CDAuto", adGUID, 16, adFldRowID
      .Fields.Append "HoleId", adGUID, 16, adFldUpdatable
      .Fields.Append "IntDate", adDBDate, 8, adFldUpdatable
      .Fields.Append "Sample_Interval", adDouble, 8, adFldUpdatable
      .Fields.Append "Interval_Top_depth", adDouble, 8, adFldUpdatable
      .Fields.Append "Interval_Bottom_depth", adDouble, 8, adFldUpdatable
      .Fields.Append "Calcimetry_Ca", adInteger, 4, adFldIsNullable
      .Fields.Append "Calcimetry_Mg", adInteger, 4, adFldIsNullable
      .Fields.Append "QFT", adDouble, 8, adFldIsNullable
      .Fields.Append "Comments", adLongVarChar, 16, adFldUpdatable
      .Fields.Append "Summary", adVarChar, 100, adFldUpdatable
      ' Use Keyset cursor type to allow updating records.
      .CursorType = adOpenKeyset
      .LockType = adLockOptimistic
      .Open
    End With
    
    With rsLithologiesNew
      .Fields.Append "CLAuto", adGUID, 16, adFldRowID
      .Fields.Append "CDAuto", adGUID, 16, adFldUpdatable
      .Fields.Append "Seq", adInteger, 5, adFldUpdatable
      .Fields.Append "Lithology", adInteger, 4, adFldUpdatable
      .Fields.Append "Lithology_pc", adDouble, 8, adFldUpdatable
      .Fields.Append "Lithology_Qualifier", adInteger, 4, adFldIsNullable
      .Fields.Append "Descriptions", adLongVarChar, 16, adFldUpdatable
      .Fields.Append "Fluorescence", adLongVarChar, 16, adFldUpdatable
      .Fields.Append "Fluorescence_pc", adDouble, 8, adFldUpdatable
      .Fields.Append "Use_for_report", adSmallInt, 2, adFldUpdatable
      ' Use Keyset cursor type to allow updating records.
      .CursorType = adOpenKeyset
      .LockType = adLockOptimistic
      .Open
    End With
End Sub

Private Sub tdbgIntervalGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim bk1 As String, bk2 As String
Dim CDAutoString As String
' To reliably compare bookmarks, you must first convert them
' into strings. You will also need to test for Null
' Bookmarks being passed by LastRow. This will occur on the
' initial display of the grid and if the user places the
' cursor on the AddNewRow and then moves off.
If rsIntervalsNew.RecordCount <> 0 Then
    If IsNull(LastRow) Then
        bk1 = ""
    Else
        bk1 = LastRow
    End If
    If Not IsNull(tdbgIntervalGrid.Bookmark) Then
        bk2 = tdbgIntervalGrid.Bookmark
        If bk1 <> bk2 Then
            Screen.MousePointer = vbHourglass
            CDAutoString = rsIntervalsNew.Fields("CDAuto")
            rsLithologiesNew.Filter = "CDAuto = " & CDAutoString
            Screen.MousePointer = vbDefault
        End If
    End If
End If
End Sub

Public Function StripString(sString As String) As String
Dim i As Integer
Dim Length As Integer
Dim sChar As String
Dim sNewString As String
'Strip out nonprintable characters
Length = Len(sString)
For i = 1 To Length
    sChar = Mid(sString, i, 1)
    If Asc(sChar) > 31 And Asc(sChar) < 127 Then
        sNewString = sNewString & sChar
    End If
Next i
StripString = sNewString
End Function

Private Sub UpdateSummaryField()
    Dim s As String
    Dim L As Integer
    Dim bFirst As Boolean
    Dim SFL As String
    Dim sRep As String
    Dim bm As Variant
    Dim sLithQual As String
    Dim sLithology As String
    
    On Error GoTo err_handler
    
    If rsIntervalsNew.BOF Or rsIntervalsNew.EOF Then Exit Sub
'
    On Error Resume Next
    rsIntervalsNew.MoveFirst
    On Error GoTo err_handler
    Do While Not rsIntervalsNew.EOF
      rsLithologiesNew.Filter = "CDAuto = " & SqlChar(rsIntervalsNew.Fields("CDAuto").Value)
      If rsIntervalsNew.RecordCount > 0 Then
          s = ""
          sRep = ""
          SFL = ""
          bFirst = True
          Do Until (rsLithologiesNew.EOF)
              If Not (bFirst) Then
                  s = s & ", "
              End If
              bFirst = False
              SFL = Str(rsLithologiesNew.Fields("Fluorescence_PC").Value)
              sRep = Str(rsLithologiesNew.Fields("Use_for_Report").Value)
              If SFL = Str(0.1) Then
                  SFL = "Trace"
              Else
                  SFL = SFL & "%"
              End If
              If sRep = 0 Then
                  sRep = ""
              Else
                  sRep = "* "
              End If
              If rsLithologiesNew.Fields("Fluorescence_PC").Value > 0 Then
                  If Not IsNull(rsLithologiesNew.Fields("Lithology_Qualifier").Value) Then
                      rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew!Lithology_Qualifier
                      s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                      If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                      rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew![Lithology]
                      s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                      & " " & Trim(Str$(rsLithologiesNew!Lithology_PC)) _
                      & "%" & " (FL " & SFL & ")"
                  Else
                     rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew![Lithology]
                      s = s & Trim(rsLitho_Dictionary!Long_Desc) _
                      & " " & Trim(Str$(rsLithologiesNew!Lithology_PC)) _
                      & "%" & " (FL " & SFL & ")"
                  End If
              Else
                   If Not IsNull(rsLithologiesNew!Lithology_Qualifier) Then
                      rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew!Lithology_Qualifier
                      s = s & Left$(rsLitho_Dictionary!Long_Desc, 5)
                      If Len(rsLitho_Dictionary!Long_Desc) > 5 Then s = s & "."
                      rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew![Lithology]
                      s = s & " " & Trim(rsLitho_Dictionary!Long_Desc) _
                      & " " & Trim(Str$(rsLithologiesNew!Lithology_PC)) _
                      & "%"
                  Else
                      rsLitho_Dictionary.Filter = "[Litho_Id] = " & rsLithologiesNew![Lithology]
                      s = s & Trim(rsLitho_Dictionary!Long_Desc) _
                      & " " & Trim(Str$(rsLithologiesNew!Lithology_PC)) _
                      & "%"
                  End If
              End If
              rsLithologiesNew.MoveNext
          Loop
      Else
          s = NOLITHTEXT
      End If
      
      If Not (rsIntervalsNew.EOF) Then
          L = rsIntervalsNew.Fields("Summary").DefinedSize
          If (Len(s) > L - 3) Then
              s = Left$(s, L - 3) & "..."
          End If
          rsIntervalsNew.Fields("Summary").Value = s
          rsIntervalsNew.Update
      End If
      rsIntervalsNew.MoveNext
    Loop
    
exit_sub:
  Exit Sub
  
err_handler:
  
  LogError Err.Number, Err.Description, Me.Name & ".cmdImport"
  Resume Next 'exit_sub
End Sub
