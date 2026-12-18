VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmTestConversion 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Unit of Measure Conversion"
   ClientHeight    =   5370
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5235
   DrawStyle       =   5  'Transparent
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTestConversion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   5235
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid lstInputUnit 
      Height          =   2715
      Left            =   210
      TabIndex        =   11
      Top             =   1170
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   4789
      _Version        =   393216
      Rows            =   11
      FixedRows       =   0
      FixedCols       =   0
      BackColorBkg    =   -2147483643
      GridLines       =   0
      GridLinesFixed  =   0
      ScrollBars      =   2
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdInvert 
      Caption         =   "Y to  X"
      Height          =   405
      Left            =   2190
      TabIndex        =   10
      Top             =   4890
      Width           =   1065
   End
   Begin VB.TextBox txtOutputValue 
      BackColor       =   &H8000000F&
      Height          =   345
      Left            =   2970
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   4140
      Width           =   1935
   End
   Begin VB.TextBox txtInputValue 
      Height          =   345
      Left            =   1020
      TabIndex        =   4
      Top             =   4140
      Width           =   1245
   End
   Begin VB.ComboBox cboUnitType 
      Height          =   315
      Left            =   1485
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   390
      Width           =   2265
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   405
      Left            =   4320
      TabIndex        =   1
      Top             =   4890
      Width           =   885
   End
   Begin VB.CommandButton cmdCalculate 
      Caption         =   "X  to Y"
      Height          =   405
      Left            =   60
      TabIndex        =   0
      Top             =   4890
      Width           =   1065
   End
   Begin MSFlexGridLib.MSFlexGrid lstOutputUnit 
      Height          =   2715
      Left            =   2790
      TabIndex        =   12
      Top             =   1170
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   4789
      _Version        =   393216
      Rows            =   11
      FixedRows       =   0
      FixedCols       =   0
      BackColorBkg    =   -2147483643
      GridLines       =   0
      GridLinesFixed  =   0
      ScrollBars      =   2
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "X Unit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   660
      TabIndex        =   9
      Top             =   840
      Width           =   1245
   End
   Begin VB.Label Label5 
      Caption         =   "Result"
      Height          =   315
      Left            =   2370
      TabIndex        =   8
      Top             =   4140
      Width           =   555
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Caption         =   "Y Unit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3300
      TabIndex        =   6
      Top             =   840
      Width           =   1245
   End
   Begin VB.Label Label3 
      Caption         =   "Value"
      Height          =   315
      Left            =   300
      TabIndex        =   5
      Top             =   4155
      Width           =   645
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Measurement Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1485
      TabIndex        =   3
      Top             =   75
      Width           =   1995
   End
End
Attribute VB_Name = "frmTestConversion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public rs_shape As ADODB.Recordset
Public rs_unit As ADODB.Recordset
Public cnn As ADODB.Connection
Public cur_cat_id As Variant
Public lErrorNumber As Long
Public ErrorMsg As String


Dim rs_Posc As ADODB.Recordset

Function ConvertUnit(X As Double, IsRefUnit As Boolean, LU_Input As Long, _
  LU_Output As Long, rs_Measurement_Units As ADODB.Recordset) As Double
  
  Dim a As Double
  Dim b As Double
  Dim c As Double
  Dim d As Double
  Dim Y As Double
  
  If IsRefUnit Then
    Y = X
  Else
    rs_Measurement_Units.Filter = "[Unit_Id]=" & LU_Input
    If rs_Measurement_Units.RecordCount = 0 Then
      MsgBox "No match found for " & LU_Input
      Exit Function
    Else
      a = rs_Measurement_Units![Factor_a]
      b = rs_Measurement_Units![Factor_b]
      c = rs_Measurement_Units![Factor_c]
      d = rs_Measurement_Units![Factor_d]
      If X = 0 Then
        Y = a / c
      Else
        Y = (a + b * X) / (c + d * X)
      End If
    End If
  End If
  
  If LU_Output = 0 Then
    ConvertUnit = Y
  Else
  
    rs_Measurement_Units.Filter = "[Unit_Id]=" & LU_Output
    If rs_Measurement_Units.RecordCount = 0 Then
      MsgBox "No match found for " & LU_Output
      Exit Function
    Else
      a = rs_Measurement_Units![Factor_a]
      b = rs_Measurement_Units![Factor_b]
      c = rs_Measurement_Units![Factor_c]
      d = rs_Measurement_Units![Factor_d]
      If Y = 0 Then
        ConvertUnit = a / -b
      Else
        ConvertUnit = (a - c * Y) / (d * Y - b)
      End If
    End If
  End If
       
  End Function

Private Sub cboUnitType_Click()
  
  Dim i As Long
  

  On Error GoTo err_handler
  
    rs_shape.AbsolutePosition = cboUnitType.ListIndex + 1
    Set rs_unit = rs_shape.Fields("Units").Value
    lstInputUnit.Clear
    lstInputUnit.Rows = rs_unit.RecordCount
    lstOutputUnit.Clear
    lstOutputUnit.Rows = rs_unit.RecordCount
    i = 0
    Do While Not rs_unit.EOF
      lstInputUnit.TextMatrix(i, 0) = rs_unit![LU_Id]
      lstInputUnit.TextMatrix(i, 1) = rs_unit![Unit_Name]
      lstOutputUnit.TextMatrix(i, 0) = rs_unit![LU_Id]
      lstOutputUnit.TextMatrix(i, 1) = rs_unit![Unit_Name]
      rs_unit.MoveNext
      i = i + 1
    Loop
    lstInputUnit.Col = 0
    lstInputUnit.Row = 0
    lstInputUnit.ColSel = 1
    lstInputUnit.RowSel = 0
    lstOutputUnit.Row = lstOutputUnit.Rows - 1
    lstOutputUnit.Col = 0
    lstOutputUnit.ColSel = 1
    lstOutputUnit.RowSel = lstOutputUnit.Rows - 1
    txtInputValue = 1
    txtOutputValue = ""
  
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cboUnitType_Click"
  Resume Next 'exit_sub
    
End Sub

Private Sub cmdCalculate_Click()
  Dim bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Dim iX As Long
  Dim iY As Long
  Dim irow As Long
  Dim nRow As Long
  
  If Not IsNull(lstInputUnit) And _
     Not IsNull(lstOutputUnit) And _
     Len(txtInputValue) > 0 _
  Then
     irow = lstInputUnit.Row
     rs_unit.Filter = "[LU_Id]=" & lstInputUnit.TextMatrix(irow, 0)
     iX = rs_unit!Unit_Id
     bRefUnit = IIf(rs_unit!SI_Flag = 1, True, False)
     nRow = lstOutputUnit.Row
     rs_unit.Filter = "[LU_Id]=" & lstOutputUnit.TextMatrix(nRow, 0)
     iY = rs_unit!Unit_Id
     If iX = 0 Then bRefUnit = True
     X = Val(txtInputValue)
     Y = ConvertUnit(X, bRefUnit, iX, iY, rs_Posc)
     txtOutputValue = Y
      
  End If
  
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdInvert_Click()
  Dim bRefUnit As Boolean
  Dim X As Double
  Dim Y As Double
  Dim iX As Long
  Dim iY As Long
  
  If Not IsNull(lstInputUnit) And _
     Not IsNull(lstOutputUnit) And _
     Len(txtInputValue) > 0 _
  Then
     rs_unit.Filter = "[LU_Id]=" & lstOutputUnit
     iX = rs_unit!Unit_Id
     bRefUnit = rs_unit!SI_Flag
     rs_unit.Filter = "[LU_Id]=" & lstInputUnit
     iY = rs_unit!Unit_Id
     If iX = 0 Then bRefUnit = True
     X = Val(txtInputValue)
     Y = ConvertUnit(X, bRefUnit, iX, iY, rs_Posc)
     txtOutputValue = Y
  End If
End Sub

Public Sub Initialise()

  Dim ssql As String
  Dim i As Long
  

  On Error GoTo err_handler
  
  ssql = "SELECT Posc_Conv.[ref_customary_unit_of_measure], " _
    & "Posc_Conv.[ref_si_unit_of_measure], Posc_Conv.[factor_a], " _
    & "Posc_Conv.[factor_b], Posc_Conv.[factor_c], Posc_Conv.[factor_d], " _
    & "Posc_Conv.Unit_Id From Posc_Conv ORDER BY " _
    & "Posc_Conv.[Unit_Id]"
    
  Set rs_Posc = New ADODB.Recordset
  rs_Posc.CursorLocation = adUseClient
  cnn.Open
  rs_Posc.Open ssql, cnn, adOpenStatic, adLockReadOnly, adCmdText
  Set rs_Posc.ActiveConnection = Nothing
  cnn.Close
  

  cboUnitType.Clear
  rs_shape.MoveFirst
  Do While Not rs_shape.EOF
    cboUnitType.AddItem rs_shape![Unit_Cat_Name]
    cboUnitType.ItemData(cboUnitType.NewIndex) = rs_shape![Unit_Cat_Id]
    rs_shape.MoveNext
  Loop
    
  rs_shape.MoveFirst
    
  If Not IsNull(cur_cat_id) Then
    For i = 0 To cboUnitType.ListCount - 1
      If cboUnitType.ItemData(i) = cur_cat_id Then
        cboUnitType.ListIndex = i
        Exit For
      End If
    Next
  End If
    
    
    
  cboUnitType = rs_shape![Unit_Cat_Name]
  
   
exit_sub:
  Exit Sub
  
err_handler:
  lErrorNumber = Err.Number  'let calling program handle error
  ErrorMsg = Err.Description
  Resume exit_sub
  
End Sub

Private Sub Form_Load()
   lstInputUnit.Rows = 0
   lstInputUnit.Cols = 2
   lstInputUnit.ColWidth(0) = 0
   lstInputUnit.ColWidth(1) = lstInputUnit.Width
   lstInputUnit.ColAlignment(1) = flexAlignLeftCenter
   lstOutputUnit.Rows = 0
   lstOutputUnit.Cols = 2
   lstOutputUnit.ColWidth(0) = 0
   lstOutputUnit.ColWidth(1) = lstOutputUnit.Width
   lstOutputUnit.ColAlignment(1) = flexAlignLeftCenter
  
   lstInputUnit.BorderStyle = flexBorderNone
   lstInputUnit.BorderStyle = flexBorderSingle

   lstOutputUnit.BorderStyle = flexBorderNone
   lstOutputUnit.BorderStyle = flexBorderSingle
End Sub


Private Sub Form_Resize()
   'Center the category
   Label1.Left = (Me.ScaleWidth / 2) - (Label1.Width / 2)
   cboUnitType.Left = (Me.ScaleWidth / 2) - (cboUnitType.Width / 2)
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Posc.Close
  Set rs_Posc = Nothing
End Sub

Private Sub txtInputValue_Validate(Cancel As Boolean)
  If Not IsNumeric(txtInputValue) Then
    MsgBox "Value should be numeric.", vbOKOnly
    Cancel = True
  End If
  
End Sub
