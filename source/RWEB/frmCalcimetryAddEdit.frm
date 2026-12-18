VERSION 5.00
Begin VB.Form frmCalcimetryAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Calcimetry Add / Edit"
   ClientHeight    =   3585
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6255
   ControlBox      =   0   'False
   HelpContextID   =   50
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   3585
   ScaleWidth      =   6255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Query"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   4440
      TabIndex        =   15
      Top             =   120
      Width           =   1695
      Begin VB.PictureBox Frame2Pic 
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   240
         ScaleHeight     =   435
         ScaleWidth      =   1305
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   480
         Width           =   1305
         Begin VB.CommandButton btnQuery 
            Caption         =   "&Auto Query..."
            Height          =   375
            Left            =   0
            TabIndex        =   17
            Top             =   0
            Width           =   1215
         End
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4680
      TabIndex        =   9
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   4680
      TabIndex        =   8
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Calcimetry"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4215
      Begin VB.TextBox txtQFTRange 
         Height          =   315
         Left            =   2430
         MaxLength       =   15
         TabIndex        =   6
         Top             =   2700
         Width           =   1065
      End
      Begin VB.TextBox txtDolomiteRange 
         Height          =   315
         Left            =   2430
         MaxLength       =   15
         TabIndex        =   5
         Top             =   2220
         Width           =   1065
      End
      Begin VB.TextBox txtCalciteRange 
         Height          =   315
         Left            =   2430
         MaxLength       =   15
         TabIndex        =   4
         Top             =   1740
         Width           =   1065
      End
      Begin VB.TextBox txtBottomDepth 
         Height          =   315
         Left            =   2430
         TabIndex        =   3
         Top             =   1260
         Width           =   1065
      End
      Begin VB.TextBox txtTopDepth 
         Height          =   315
         Left            =   2430
         TabIndex        =   2
         Top             =   780
         Width           =   1065
      End
      Begin VB.TextBox txtReportDate 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   2430
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "QFT Range"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   2760
         Width           =   2205
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Dolomite Range"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   2280
         Width           =   2205
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Calcite Range"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   1800
         Width           =   2205
      End
      Begin VB.Label lblBottomDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Bottom Depth (x)"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   1320
         Width           =   2205
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Top Depth (x)"
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   840
         Width           =   1965
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Report Date"
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   360
         Width           =   1965
      End
   End
End
Attribute VB_Name = "frmCalcimetryAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dDate As Date
Public Retval As Integer

Dim cu As UOM


Private lOldButtonLeft As Long


Public Sub Initialise()
    Dim i As Integer
    
    'xCentre Me

End Sub

Public Sub InitialiseAdd()
   Initialise
   
   Me.Caption = "Add Calcimetry Interval"
   btnOK.Caption = "Add"
   btnCancel.Visible = True
   ControlsChanged Me, True
   'lOldButtonLeft = btnOK.left

End Sub

Public Sub InitialiseEdit()
   Initialise
   
   If bWriteOK Then
      Me.Caption = "Edit Calcimetry Interval"
   Else
      Me.Caption = "View Calcimetry Interval"
   End If
    
   btnOK.Caption = "OK"
   btnCancel.Visible = True
   ControlsChanged Me, False
   'lOldButtonLeft = btnOK.left
End Sub

Private Function ValidateInterval()
    Dim sValidate As String
    Dim i As Integer
    Dim sNAmes As Variant
    
    sValidate = ""
    ValidateInterval = False
    
    ' Interval* fields  are mandatory
    If Not (IsValidDouble(txtTopDepth.Text)) Or Len(txtTopDepth.Text) = 0 Then
            sValidate = "Top_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtTopDepth)
            GoTo ValidationError
    End If
     If Not (IsValidDouble(txtBottomDepth.Text)) Or Len(txtBottomDepth.Text) = 0 Then
            sValidate = "Bottom_Depth" & VNOTDOUBLE
            Call MoveToTextBox(txtBottomDepth)
            GoTo ValidationError
    End If
   
    
    ValidateInterval = True
Exit Function
    

ValidationError:
    ' A validation error has occurred
     MsgBox (VERRORMSG & sValidate)
    ValidateInterval = False

End Function

Private Sub btnCancel_Click()
    Retval = Cancel
    'btnOK.left = lOldButtonLeft
    Hide
 
End Sub

Private Sub btnOK_Click()
    
    

    If Not IsNumeric(txtTopDepth.Text) Then
           MsgBox "Top_Depth entry must be numeric.", 48, "Numeric Error"
           Me!txtTopDepth.SetFocus
           Exit Sub
    End If
    
    If Not IsNumeric(txtBottomDepth.Text) Then
           MsgBox "Bottom_Depth entry must be numeric.", 48, "Numeric Error"
           Me!txtBottomDepth.SetFocus
           Exit Sub
    End If
    
      
    If ValidateInterval Then
        'btnOK.left = lOldButtonLeft
        Retval = ok
        Hide
    End If

End Sub


Private Sub btnQuery_Click()
On Error GoTo err_handler

'Dim dbCalcimetry As DAO.Database
Dim rsCalcimetry As ADODB.Recordset
Dim i As Integer
Dim sMsg
Dim sTopDepth, sBottomDepth As String
Dim sSql As String
Dim vDepth As Variant



    'This procedure queries the Cuttings Header Table and extracts the Min
    'and Max data for Calcite, Dolomite and the QFT data if Any.
    'It then concatenates the results and places the range in each
    'respective text box on the form.
    
    vDepth = cu.storeY("Cuttings_Description_Header_Table", _
      "Interval_Top_Depth", txtTopDepth.Text)
    sTopDepth = IIf(IsNull(vDepth), "0", Format(vDepth, "0.00"))
    
    vDepth = cu.storeY("Cuttings_Description_Header_Table", _
      "Interval_Bottom_Depth", txtBottomDepth.Text)
    sBottomDepth = IIf(IsNull(vDepth), "1000000", Format(vDepth, "0.00"))
    
    sSql = "SELECT MIN(Cuttings_Description_Header_Table.Calcimetry_Ca) AS [Min_Cal], " _
      & "MAX(Cuttings_Description_Header_Table.Calcimetry_Ca) AS [Max_Cal], " _
      & "MIN(Cuttings_Description_Header_Table.Calcimetry_mg) AS [Min_Dol], " _
      & "MAX(Cuttings_Description_Header_Table.Calcimetry_mg) AS [Max_Dol], " _
      & "MIN(Cuttings_Description_Header_Table.QFT) AS [Min_QFT], " _
      & "MAX(Cuttings_Description_Header_Table.QFT) AS [Max_QFT] " _
      & " FROM (Morning_Report_Table INNER JOIN Cuttings_Description_Header_Table " _
      & " ON Morning_Report_Table.HoleID = Cuttings_Description_Header_Table.HoleID) " _
      & " WHERE (Cuttings_Description_Header_Table.HoleID = " & SqlChar(Current.Well.HoleID) & ") " _
      & " AND (Cuttings_Description_Header_Table.Interval_Top_Depth >= " & sTopDepth & ") " _
      & " AND (Cuttings_Description_Header_Table.Interval_Bottom_Depth <= " & sBottomDepth & ")"
      
     Set rsCalcimetry = New ADODB.Recordset
     rsCalcimetry.CursorLocation = adUseClient
     RWEB_Open
     rsCalcimetry.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
     Set rsCalcimetry.ActiveConnection = Nothing
     RWEB_Close
    
  ' Set dbCalcimetry = OpenDatabase(sdbpathname)
    If Not Len(Trim(txtTopDepth.Text)) = 0 And Not Len(Trim(txtBottomDepth.Text)) = 0 Then
        'Get Min Max Calcite data
        'sMsg = "SELECT " _
        '    & "Min(Calcimetry_Ca) AS [Min calcite], " _
        '    & "Max(Calcimetry_Ca)AS [Max Calcite] " _
        '    & "FROM Cuttings_Description_Header_Table WHERE " _
        '    & "(([Well Sequence] = " & Str$(WellID) & ")" _
        '    & " AND (Interval_Top_Depth >= " & txtTopDepth.Text & ")" _
        '    & " AND (Interval_Bottom_Depth <= " & txtBottomDepth.Text & "))"
                 
    '    sMsg = " SELECT Min(Cuttings_Description_Header_Table.Calcimetry_Ca) AS [Min Cal], " _
    '            & "Max(Cuttings_Description_Header_Table.Calcimetry_Ca) AS [Max Cal] " _
    '            & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
    '            & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
    '            & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
    '            & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
    '            & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
    '            Debug.Print sMsg
    '    Set rsCalcimetry = dbCalcimetry.OpenRecordset(sMsg)
    '    On Error Resume Next
    '    rsCalcimetry.MoveFirst
        If IsNull(rsCalcimetry.fields("Max_Cal").value) Or rsCalcimetry.fields("Max_Cal").value = 0 Then
            i = MsgBox("No Data for Calcite in selected Interval . Continue?", _
                vbYesNo + vbQuestion, "No data")
            If i = vbYes Then
                txtCalciteRange.Text = "No Valid Data"
    '            rsCalcimetry.Close
            Else
                rsCalcimetry.Close
                Set rsCalcimetry = Nothing
    '           dbCalcimetry.Close
                Exit Sub
            End If
        Else
            txtCalciteRange.Text = rsCalcimetry.fields("Min_Cal").value _
                    & " - " & rsCalcimetry.fields("Max_Cal").value & " %"
        End If
        
        'Get Min Max Dolomite Data
        'sMsg = " SELECT Min(Cuttings_Description_Header_Table.Calcimetry_mg) AS [Min Dol], " _
        '        & "Max(Cuttings_Description_Header_Table.Calcimetry_mg) AS [Max Dol]" _
        '        & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
        '        & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
        '        & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
        '        & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
        '        & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
            
        'Set rsCalcimetry = dbCalcimetry.OpenRecordset(sMsg)
    
        If IsNull(rsCalcimetry.fields("Max_Dol").value) Or rsCalcimetry.fields("Max_Dol").value = 0 Then
            i = MsgBox("No Data for Dolomite in selected Interval . Continue?", _
                vbYesNo + vbQuestion, "No data")
            If i = vbYes Then
                txtDolomiteRange.Text = "No Valid Data"
         '      rsCalcimetry.Close
            Else
                rsCalcimetry.Close
          '     dbCalcimetry.Close
                Set rsCalcimetry = Nothing
                Exit Sub
            End If
        Else
            txtDolomiteRange.Text = rsCalcimetry.fields("Min_Dol").value _
                    & " - " & rsCalcimetry.fields("Max_Dol").value & " %"
        End If

       'Get Min Max QFT Data
       ' sMsg = " SELECT Min(Cuttings_Description_Header_Table.[QFT]) AS [Min QFT], " _
       '         & "Max(Cuttings_Description_Header_Table.[QFT]) AS [Max QFT]" _
       '         & "FROM Cuttings_Description_Header_Table INNER JOIN Cuttings_Lithology_Table ON " _
       '         & "Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " _
       '         & " WHERE (((Cuttings_Description_Header_Table.[Well Sequence])= " & WellID & ")" _
       '         & " AND ((Cuttings_Description_Header_Table.[QFT])<> 0)" _
       '         & " AND ((Cuttings_Description_Header_Table.Interval_Top_Depth) >= " & sTopDepth & ")" _
       '         & " AND ((Cuttings_Description_Header_Table.Interval_Bottom_Depth) <= " & sBottomDepth & "))"
            
       ' Set rsCalcimetry = dbCalcimetry.OpenRecordset(sMsg)
    
        If IsNull(rsCalcimetry.fields("Max_QFT").value) Or rsCalcimetry.fields("Max_QFT").value = 0 _
          Or rsCalcimetry.fields("Min_QFT").value = 0 _
        Then
            i = MsgBox("No Data for QFT in selected Interval.", _
                vbOKOnly + vbInformation, "No data")
                txtQFTRange.Text = "No Valid Data"
                rsCalcimetry.Close
                Set rsCalcimetry = Nothing
            '   dbCalcimetry.Close
                Exit Sub
        Else
            txtQFTRange.Text = rsCalcimetry.fields("Min_QFT").value _
                    & " - " & rsCalcimetry.fields("Max_QFT").value & " %"
        End If

        
      ' rsCalcimetry.Close
    Else
        i = MsgBox("Enter a Top and Bottom Interval First.", vbOKOnly + vbExclamation, "Error")
        'rsCalcimetry.Close
        'dbCalcimetry.Close
        If Not rsCalcimetry Is Nothing Then
          rsCalcimetry.Close
          Set rsCalcimetry = Nothing
          Exit Sub
        End If
    End If
    
    If Not rsCalcimetry Is Nothing Then
      ' dbCalcimetry.Close
        rsCalcimetry.Close
        Set rsCalcimetry = Nothing
    End If
    
exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnQuery_Click"
  Resume Next 'exit_sub
  
End Sub

Private Sub Form_Activate()
    txtTopDepth.SetFocus
End Sub

Private Sub Form_Load()
   FontFormControls Me
   
   Set cu = New PDSIUOM.UOM
   cu.Load cnRweb.connectionString, Cur_DisplayUnit
   LockFormControls Me
   btnCancel.Enabled = True
   
End Sub

Private Sub txtBottomDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCalciteRange_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtCalciteRange, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDolomiteRange_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtDolomiteRange, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtQFTRange_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtQFTRange, 15)
    If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtTopDepth_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
