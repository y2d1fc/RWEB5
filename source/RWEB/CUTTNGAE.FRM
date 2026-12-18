VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCuttingsAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Cuttings Description"
   ClientHeight    =   4425
   ClientLeft      =   2865
   ClientTop       =   2625
   ClientWidth     =   7455
   ControlBox      =   0   'False
   HelpContextID   =   9
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4425
   ScaleWidth      =   7455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame4 
      Caption         =   "QFT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   4080
      TabIndex        =   18
      Top             =   1560
      Width           =   3255
      Begin VB.TextBox txtQFT 
         Height          =   315
         Left            =   1320
         TabIndex        =   5
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "QFT"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   420
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Calcimetry "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   4080
      TabIndex        =   15
      Top             =   120
      Width           =   3255
      Begin VB.TextBox txtDolomite 
         Height          =   315
         Left            =   1320
         MaxLength       =   10
         TabIndex        =   4
         Top             =   840
         Width           =   1815
      End
      Begin VB.TextBox txtCalcite 
         Height          =   315
         Left            =   1320
         MaxLength       =   10
         TabIndex        =   3
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Dolomite %"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   900
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Calcite %"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   420
         Width           =   1095
      End
   End
   Begin VB.Frame Frame3 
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
      Height          =   1215
      Left            =   120
      TabIndex        =   13
      Top             =   2640
      Width           =   7215
      Begin VB.TextBox txtComments 
         Height          =   735
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   240
         Width           =   6855
      End
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "&Add"
      Height          =   375
      Left            =   2520
      TabIndex        =   7
      Top             =   3960
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3960
      TabIndex        =   8
      Top             =   3960
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Interval Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   3855
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   315
         Left            =   2160
         TabIndex        =   20
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16056321
         CurrentDate     =   36710
      End
      Begin VB.TextBox txtBottom 
         Height          =   315
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1800
         Width           =   1575
      End
      Begin VB.TextBox txtTop 
         Height          =   315
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   1
         Top             =   1320
         Width           =   1575
      End
      Begin VB.TextBox txtInterval 
         Height          =   315
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   0
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Date"
         Height          =   255
         Left            =   450
         TabIndex        =   14
         Top             =   420
         Width           =   1575
      End
      Begin VB.Label lblBottom 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Bottom Depth (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   12
         Top             =   1860
         Width           =   1995
      End
      Begin VB.Label lblTop 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval Top Depth (x)"
         Height          =   255
         Left            =   270
         TabIndex        =   11
         Top             =   1380
         Width           =   1785
      End
      Begin VB.Label lblInterval 
         Alignment       =   1  'Right Justify
         Caption         =   "Interval (x)"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   900
         Width           =   1965
      End
   End
End
Attribute VB_Name = "frmCuttingsAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public Retval As Integer
Public dEarliestDate As Date
Public fLastTopDepth As Double
Public fLastBottomDepth As Double
Private bStopChanges As Boolean
Private bLoaded As Boolean



Function InitialiseAdd()
On Error Resume Next
    ' Set up the Add screen
    Caption = "Add Interval"
    btnAction.Caption = "Add"
    btnCancel.Visible = True
    dtpDate.Value = Date
    txtInterval.Text = ""
    txtTop.Text = ""
    txtBottom.Text = ""
    txtComments.Text = ""
    
    bStopChanges = False
    ControlsChanged Me, True
    
    'xCentre Me
   bLoaded = True
    
End Function


Function InitialiseEdit()
    On Error Resume Next
    ' Set up the Add screen
    Caption = "Edit Interval"
    btnAction.Caption = "OK"
    btnCancel.Visible = True
    
    bStopChanges = False
    ControlsChanged Me, False
    'xCentre Me

   bLoaded = True
   
End Function


Private Function Validate() As String


    Dim i As Long
    

    On Error Resume Next
    Validate = ""
    
    ' Mandatory fields
   ' If Not (Len(txtDate.Text) > 0) Then
   '     Validate = "Date" & VMANDATORY
   '     Call MoveToTextBox(txtDate)
        
    If Not (Len(txtInterval.Text) > 0) Then
        Validate = "Interval" & VMANDATORY
        Call MoveToTextBox(txtInterval)
        
    ElseIf Not (Len(txtBottom.Text) > 0) Then
        Validate = "Bottom" & VMANDATORY
        Call MoveToTextBox(txtBottom)
        
    ElseIf Not (Len(txtTop.Text) > 0) Then
        Validate = "Top" & VMANDATORY
        Call MoveToTextBox(txtTop)
   
    ' The Date is a date
    'ElseIf Not (IsValidDate(txtDate.Text)) Then
    '    Validate = "Date" & VNOTDATE
    '    Call MoveToTextBox(txtDate)
        
    ' The date is later than spud
    ElseIf Not (dtpDate.Value >= CDate(dEarliestDate)) Then
        Validate = "Date should not be earlier than SpudDate (" & Format(dEarliestDate, sDATEFORMAT) & ")"
        Call MoveToTextBox(dtpDate)
    
    ' Double fields contain long data only
    ElseIf Not (IsValidDouble(txtInterval.Text)) Then
        Validate = "Interval" & VNOTDOUBLE
        Call MoveToTextBox(txtInterval)

    ElseIf Not (IsValidDouble(txtBottom.Text)) Then
        Validate = "Bottom" & VNOTDOUBLE
        Call MoveToTextBox(txtBottom)

    ElseIf Not (IsValidDouble(txtTop.Text)) Then
        Validate = "Top" & VNOTDOUBLE
        Call MoveToTextBox(txtTop)
    
    ElseIf IsValidDouble(txtTop.Text) Then
    '
    '   Test Top_Depth is not above than kick-off depth
        If UBound(ParentHoles, 2) > 0 Then
          For i = 1 To UBound(ParentHoles, 2)
            If Current.Well.HoleID = ParentHoles(3, i) Then
              If val(txtTop.Text) < ParentHoles(2, i) Then
                Validate = "Start_Depth cannot be above kick-off depth, of " _
                  & Trim(Str(ParentHoles(2, i)))
                Call MoveToTextBox(txtTop)
                Exit For
              End If
            End If
          Next
        End If
     
    ElseIf Not (IsValidDouble(txtCalcite.Text)) Then
        Validate = "Calcite" & VNOTDOUBLE
        Call MoveToTextBox(txtCalcite)

    ElseIf Not (IsValidDouble(txtDolomite.Text)) Then
        Validate = "Dolomite" & VNOTDOUBLE
        Call MoveToTextBox(txtDolomite)

    ElseIf Not (IsValidDouble(txtQFT.Text)) Then
        Validate = "QFT" & VNOTDOUBLE
        Call MoveToTextBox(txtQFT)

    ElseIf Len(txtCalcite.Text) > 0 Then
        If (txtCalcite.Text < 0) Or (txtCalcite.Text > 100) Then
                Validate = "Calcite Data must lie between 0 and 100"
                Call MoveToTextBox(txtCalcite)
        End If

    ElseIf Len(txtDolomite.Text) > 0 Then
        If (txtDolomite.Text < 0) Or (txtDolomite.Text > 100) Then
                Validate = "Dolomite Data must lie between 0 and 100"
                Call MoveToTextBox(txtDolomite)
        End If

    ElseIf Len(txtQFT.Text) > 0 Then
        If (txtQFT.Text < 0) Or (txtQFT.Text > 100) Then
                Validate = "QFT Data must lie between 0 and 100"
                Call MoveToTextBox(txtQFT)
        End If
        
    'Interval = Bottom - Top
    ElseIf ((S2L(txtBottom.Text) - S2L(txtTop.Text)) <> S2L(txtInterval)) Then
        Validate = "Interval = Bottom - Top_Depths"
        Call MoveToTextBox(txtInterval)
    'End If

    ElseIf (S2L(txtBottom.Text) <= S2L(txtTop.Text)) Then
        Validate = "Bottom_Depth must be LOWER than Top_Depth"
        Call MoveToTextBox(txtBottom)
        
    'ElseIf Not frmCuttingsHeader.dsCuttings.Recordset.EOF And Not (S2L(txtTop.Text) > fLastTopDepth And S2L(txtBottom.Text) > fLastBottomDepth) Then
    '    Validate = "New Interval must be > last existing Interval"
    '    Call MoveToTextBox(txtTop)
    End If
    
    If Len(txtComments.Text) = 0 Then
        txtComments.Text = sEmptyMemo
    End If
    
   

    
    

End Function

Private Sub btnAction_Click()
On Error Resume Next
    Dim sValidate As String
    ' Validation
    sValidate = Validate
    
    If Len(sValidate) = 0 Then
        Retval = ok
        Hide
    Else
        MsgBox (VERRORMSG & sValidate)
    End If
    
End Sub


Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub








Private Sub dtpDate_Change()
  dtpDate.DataChanged = True
End Sub

Private Sub Form_Activate()
  If frmCuttingsHeader.bEditOK Then
    dtpDate.SetFocus
  Else
    btnCancel.SetFocus
  End If
End Sub


Private Sub Form_Load()
   FontFormControls Me
   
   dtpDate.CustomFormat = "dd-MMM-yyyy"
   dtpDate.Format = dtpCustom
   bLoaded = False 'True
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    ' Block the user's cancel
    
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If

End Sub



Private Sub txtBottom_Change()
   If Not bLoaded Then Exit Sub
    
    On Error Resume Next
    If Not bStopChanges Then
        bStopChanges = True
        txtInterval.Text = S2D(txtBottom.Text) - S2D(txtTop.Text)
        If S2D(txtInterval.Text) < 0# Then
            txtInterval.Text = "0"
        End If
        bStopChanges = False
    End If

End Sub

Private Sub txtBottom_KeyPress(KeyAscii As Integer)
    
    'Call TruncateField(txtBottom, 6)
    

End Sub





Private Sub txtInterval_Change()
   
   If Not bLoaded Then Exit Sub
   
   On Error Resume Next
   If Not bStopChanges Then
        bStopChanges = True
        
        txtBottom.Text = S2D(txtTop.Text) + S2D(txtInterval.Text)
        If S2D(txtBottom.Text) < 0# Then
            txtBottom.Text = "0"
        End If
        bStopChanges = False
    End If
End Sub

Private Sub txtInterval_KeyPress(KeyAscii As Integer)
   
    'Call TruncateField(txtInterval, 6)
    
 
End Sub



Private Sub txtTop_Change()
   
   If Not bLoaded Then Exit Sub
   
   On Error Resume Next
    If Not bStopChanges Then
        bStopChanges = True
        txtBottom.Text = S2D(txtTop.Text) + S2D(txtInterval.Text)
        If S2D(txtInterval.Text) < 0# Then
            txtInterval.Text = "0"
        End If
        bStopChanges = False
    End If
    
End Sub

Private Sub txtTop_KeyPress(KeyAscii As Integer)
    'Call TruncateField(txtTop, 6)

End Sub


