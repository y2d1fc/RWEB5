VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmSetCategoryUnits 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Units Of Measure Administration"
   ClientHeight    =   6630
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   7320
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSetCategoryUnits.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   552.5
   ScaleMode       =   0  'User
   ScaleWidth      =   743.817
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin TrueOleDBGrid60.TDBGrid tdbgCategory 
      Height          =   5010
      Left            =   0
      OleObjectBlob   =   "frmSetCategoryUnits.frx":0442
      TabIndex        =   11
      Top             =   0
      Width           =   4800
   End
   Begin VB.PictureBox Picture1 
      Align           =   4  'Align Right
      Height          =   6630
      Left            =   5055
      ScaleHeight     =   6570
      ScaleWidth      =   2205
      TabIndex        =   0
      Top             =   0
      Width           =   2265
      Begin VB.CommandButton cmdIntegrity 
         Caption         =   "Check Data Integrity..."
         Height          =   495
         Left            =   330
         TabIndex        =   13
         ToolTipText     =   "Integrity check:  Removes fields not defined in database, and adds new fields for assignment of units"
         Top             =   4950
         Width           =   1572
      End
      Begin VB.CommandButton cmdAddReference 
         Caption         =   "Add Ref. Unit..."
         Height          =   495
         Left            =   330
         TabIndex        =   12
         Top             =   2526
         Width           =   1572
      End
      Begin VB.CommandButton cmdTestConversion 
         Caption         =   "Test Conversion..."
         Height          =   495
         Left            =   330
         TabIndex        =   10
         Top             =   4344
         Width           =   1572
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   495
         Left            =   330
         TabIndex        =   9
         Top             =   6060
         Width           =   1572
      End
      Begin VB.CommandButton cmdAdvanced 
         Caption         =   "Set Field Units..."
         Height          =   495
         Left            =   330
         TabIndex        =   8
         Top             =   3738
         Width           =   1572
      End
      Begin VB.CommandButton cmdAddCategory 
         Caption         =   "Add Category..."
         Height          =   495
         Left            =   330
         TabIndex        =   7
         Top             =   1920
         Width           =   1572
      End
      Begin VB.CommandButton cmdNewUnit 
         Caption         =   "Assign Units to Categories ..."
         Height          =   495
         Left            =   330
         TabIndex        =   6
         Top             =   3120
         Width           =   1572
      End
      Begin VB.Frame Frame1 
         Caption         =   "Output Units:"
         Height          =   1452
         Left            =   150
         TabIndex        =   1
         Top             =   120
         Width           =   1932
         Begin VB.OptionButton optImperial 
            Caption         =   "Imperial"
            Height          =   252
            Left            =   120
            TabIndex        =   5
            Top             =   520
            Width           =   1065
         End
         Begin VB.OptionButton optMetric 
            Caption         =   "Metric"
            Height          =   252
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Value           =   -1  'True
            Width           =   1005
         End
         Begin VB.OptionButton optAPI 
            Caption         =   "API"
            Height          =   252
            Left            =   120
            TabIndex        =   3
            Top             =   800
            Width           =   612
         End
         Begin VB.OptionButton optCustom 
            Caption         =   "Custom"
            Height          =   252
            Left            =   120
            TabIndex        =   2
            Top             =   1080
            Width           =   852
         End
      End
   End
End
Attribute VB_Name = "frmSetCategoryUnits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public cnn As ADODB.Connection          'database connection object
Public dField As String                 'units display field
Public strConn As String                'database connection string
Public rs_cat As ADODB.Recordset
Public rs_unit As ADODB.Recordset
Public rs_shape As ADODB.Recordset
Public cur_cat_id As Variant
Public cur_grid_bm As Variant
Public cur_cat_Name As Variant
Public cur_LU_Unit_id As Variant
Public bProgrammer As Boolean
Public lErrorNumber As Long
Public sErrorMsg As String
Dim bDataChanged As Boolean

Private Sub cmdAddCategory_Click()
  frmAddCategory.Show vbModal
End Sub

Private Sub cmdAddReference_Click()
  
  frmAddPosc.Show vbModal

End Sub

Private Sub cmdAdvanced_Click()
  cur_grid_bm = tdbgCategory.Bookmark
  frmSetUnitsProgrammer.Show vbModal
  RefetchData
End Sub

Private Sub cmdCancel_Click()
  Unload Me
End Sub

Private Sub cmdClose_Click()
  Hide
  'Unload Me
End Sub

Private Sub cmdIntegrity_Click()

  
  Load frmIntegrity
  frmIntegrity.Show vbModal
  
  Select Case frmIntegrity.iResult
    Case 1
       'Do nothing
    Case 2
       'refresh data
       RefetchData
   End Select
   
   Unload frmIntegrity
   
End Sub

Private Sub cmdNewUnit_Click()
  cur_grid_bm = tdbgCategory.Bookmark
  frmAddUnit.Show vbModal
  RefetchData
End Sub

Private Sub cmdTestConversion_Click()
  
  Load frmTestConversion
  
  With frmTestConversion
    Set .cnn = cnn
    Set .rs_shape = rs_shape
    Set .rs_unit = rs_unit
    .cur_cat_id = cur_cat_id
    .Initialise
    If .lErrorNumber <> 0 Then
      lErrorNumber = .lErrorNumber
      sErrorMsg = .ErrorMsg
      LogError lErrorNumber, sErrorMsg, "frmTestConversion.Initialise"
      Unload frmTestConversion
      Unload Me
      Exit Sub
    End If
  End With
  
  frmTestConversion.Show vbModal  'form will unload itself
  
End Sub

Private Sub Form_Activate()
  Me.Move 0, 0, Screen.Width * 0.6, Screen.Height * 0.8
End Sub

Private Sub Form_Load()

  bDataChanged = False
  cur_cat_id = Null
  cur_grid_bm = Null

End Sub
Public Sub Initialise()

  Select Case dField
      Case "MetricUnits_Id"
        optMetric = True
        tdbgCategory.Splits(0).Caption = "Output Units = " & "Metric"
      Case "ImperialUnits_Id"
        optImperial = True
        tdbgCategory.Splits(0).Caption = "Output Units = " & "Imperial"
      Case "API_Units_Id"
        optAPI = True
        tdbgCategory.Splits(0).Caption = "Output Units = " & "API"
      Case "CustomUnits_Id"
        optCustom = True
        tdbgCategory.Splits(0).Caption = "Output Units = " & "Custom"
  End Select
  
  cmdAddCategory.Visible = bProgrammer
  cmdNewUnit.Visible = bProgrammer
  cmdIntegrity.Visible = bProgrammer
  cmdAddReference.Visible = bProgrammer
  
  
End Sub
Public Sub RefetchData()

   Dim sqlShape As String
   Dim sqlCat As String
   Dim sqlUnit As String
   Dim sqlConv As String
   Dim SqlShape2 As String
   
   On Error GoTo err_handler
   
   
   Set rs_shape = Nothing
   Set rs_cat = Nothing
   Set rs_unit = Nothing
   
   Set cnn = New ADODB.Connection
   cnn.CursorLocation = adUseClient
   cnn.ConnectionString = strConn

   cnn.Open
     
     
   sqlCat = "{SELECT LU_Unit_Categories.Unit_Cat_Id, " _
     & "LU_Unit_Categories.Unit_Cat_Name " _
     & "FROM LU_Unit_Categories ORDER BY Unit_Cat_Name} "
     
   sqlUnit = "{SELECT LU_Units.LU_Id, " _
     & "LU_Units.Unit_Id, " _
     & "LU_Units.Unit_Cat_Id, " _
     & "LU_Units.Unit_Name, " _
     & "LU_Units.Unit_LongName, " _
     & "LU_Units.SI_Flag " _
     & "From LU_Units} "
     
  
   sqlShape = "SHAPE " & sqlCat & "AS Categories " _
    & "APPEND (" & sqlUnit & "AS Units " _
    & "RELATE Unit_Cat_Id to Unit_Cat_Id) AS Units "
    
   Set rs_shape = New ADODB.Recordset
   rs_shape.CursorLocation = adUseClient
   rs_shape.Properties("Update Criteria") = adCriteriaKey
   rs_shape.Open sqlShape, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
   
   Set rs_shape.ActiveConnection = Nothing
   Set rs_unit = New ADODB.Recordset
      
   cnn.Close
 
   If rs_shape.RecordCount = 0 Then
     lErrorNumber = 120
     sErrorMsg = "Reference tables LU_Units or LU_Unit_Categories have no data."
     Exit Sub
   End If
   If Not bProgrammer Then
     rs_shape.Filter = "[Unit_Cat_Id] > 0"
   End If
   
   tdbgCategory.DataSource = rs_shape
   tdbgCategory.ReBind
   
   With tdbgCategory
     .Columns(0).Visible = False  'LU_Unit_Categories.Unit_Cat_Id
     .Columns(1).Visible = True   'LU_Unit_Categories.Unit_Cat_Name
     .Columns(2).Visible = False  'LU_Units.LU_Id
     .Columns(3).Visible = False  'LU_Units.Unit_Id
     .Columns(4).Visible = False  'LU_Units.Unit_Cat_Id
     .Columns(5).Visible = True   'LU_Units.Unit_Name
     .Columns(6).Visible = True   'LU_Units.Unit_LongName
     .Columns(7).Visible = False  'LU_Units.SI_Flag
     .Columns(1).Caption = "Measurement Category"
     .Columns(1).Width = 300
     .Columns(5).Caption = "Unit Label"
     .Columns(5).Width = 115
     .Columns(6).Caption = "Unit Description"
     .Columns(6).Width = 250
   End With
      
   If Not IsNull(cur_grid_bm) Then
       tdbgCategory.Bookmark = cur_grid_bm
   End If
     
      
exit_sub:
  Exit Sub
  
err_handler:
  lErrorNumber = Err.Number
  sErrorMsg = Err.Description
  Resume exit_sub
 
   
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = 0 Then
    Cancel = True
    Hide
  End If
End Sub

Private Sub Form_Resize()

If WindowState <> vbMinimized Then
    Picture1.Move Me.ScaleWidth - Picture1.Width - 50, _
      0, _
      Picture1.Width, _
      Me.ScaleHeight

    tdbgCategory.Move 0, _
      0, _
      Me.ScaleWidth - Picture1.Width - 5, _
      Me.ScaleHeight
      
    cmdClose.Move cmdIntegrity.Left, _
      Me.Height - cmdClose.Height - 600, _
      cmdClose.Width, _
      cmdClose.Height
      
  
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  
 
    
  If bDataChanged Then
        
    OpenSettingsRS
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", dField
    SaveSettingsRS
    
  End If
  

End Sub

Private Sub optAPI_Click()
  dField = "API_Units_Id"
  Initialise
  bDataChanged = True
End Sub

Private Sub optCustom_Click()
  dField = "CustomUnits_Id"
  Initialise
  bDataChanged = True
End Sub

Private Sub optImperial_Click()
  dField = "ImperialUnits_Id"
  Initialise
  bDataChanged = True
End Sub

Private Sub optMetric_Click()
  dField = "MetricUnits_Id"
  Initialise
  bDataChanged = True
End Sub






Private Sub tdbgCategory_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  cur_cat_id = tdbgCategory.Columns(0).Value
  cur_cat_Name = tdbgCategory.Columns(1).Value
  cur_LU_Unit_id = tdbgCategory.Columns(2).Value
  cmdNewUnit.Enabled = Not IsNull(cur_cat_id) And cur_cat_id <> 0
  cmdAddCategory.Enabled = Not IsNull(cur_cat_id)
End Sub
