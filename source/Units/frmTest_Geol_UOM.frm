VERSION 5.00
Begin VB.Form frmTest_Geol_UOM 
   Caption         =   "Test Geol_UOM"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   8355
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtDisplayUnit 
      Height          =   375
      Left            =   390
      TabIndex        =   19
      Text            =   "DisplayUnit"
      Top             =   720
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Field Conversion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6735
      Left            =   180
      TabIndex        =   2
      Top             =   1590
      Width           =   4455
      Begin VB.TextBox txtCalcFromSI 
         Height          =   315
         Left            =   1320
         TabIndex        =   36
         Top             =   3705
         Width           =   1275
      End
      Begin VB.CommandButton cmdCalcFromSI 
         Caption         =   "CalcFromSI"
         Height          =   375
         Left            =   210
         TabIndex        =   35
         Top             =   3690
         Width           =   1065
      End
      Begin VB.CommandButton cmdFetchUnits 
         Caption         =   "Fetch Units"
         Height          =   375
         Left            =   2850
         TabIndex        =   34
         Top             =   5490
         Width           =   1365
      End
      Begin VB.ListBox List1 
         Height          =   1815
         Left            =   2850
         TabIndex        =   33
         Top             =   3630
         Width           =   1365
      End
      Begin VB.TextBox txtUnitCategory 
         Height          =   315
         Left            =   2850
         TabIndex        =   31
         Text            =   " "
         Top             =   3210
         Width           =   1365
      End
      Begin VB.CommandButton cmdCalcsi 
         Caption         =   "calcsi"
         Height          =   495
         Left            =   240
         TabIndex        =   30
         Top             =   3090
         Width           =   675
      End
      Begin VB.TextBox txtCalcsi 
         Height          =   315
         Left            =   990
         TabIndex        =   29
         Top             =   3195
         Width           =   1605
      End
      Begin VB.TextBox txtInputUnit 
         Height          =   315
         Left            =   2910
         TabIndex        =   27
         Text            =   "ft"
         Top             =   1740
         Width           =   1365
      End
      Begin VB.CommandButton cmdLoadUOMSI 
         Caption         =   "Load uomsi "
         Height          =   405
         Left            =   270
         TabIndex        =   26
         Top             =   1680
         Width           =   1275
      End
      Begin VB.CommandButton cmdLoadUOM3 
         Caption         =   "Load uom "
         Height          =   405
         Left            =   240
         TabIndex        =   25
         Top             =   1230
         Width           =   1275
      End
      Begin VB.CommandButton cmdUOM_New 
         Caption         =   "Load uom_new"
         Height          =   405
         Left            =   240
         TabIndex        =   24
         Top             =   780
         Width           =   1275
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Time for 1000 executions"
         Height          =   465
         Left            =   210
         TabIndex        =   23
         Top             =   6150
         Width           =   1635
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   2010
         TabIndex        =   22
         Text            =   " "
         Top             =   6210
         Width           =   885
      End
      Begin VB.CommandButton Command1 
         Caption         =   "label"
         Height          =   495
         Left            =   210
         TabIndex        =   21
         Top             =   5490
         Width           =   675
      End
      Begin VB.TextBox txtLabel 
         Height          =   315
         Left            =   960
         TabIndex        =   20
         Top             =   5580
         Width           =   1575
      End
      Begin VB.CheckBox chkLoaded 
         Caption         =   "UOM Loaded"
         Height          =   285
         Left            =   300
         TabIndex        =   17
         Top             =   2280
         Width           =   1455
      End
      Begin VB.CommandButton cmdUnloadUOM 
         Caption         =   "unload"
         Height          =   495
         Left            =   3690
         TabIndex        =   16
         Top             =   6150
         Width           =   675
      End
      Begin VB.TextBox txtStoreY 
         Height          =   315
         Left            =   960
         TabIndex        =   14
         Top             =   4800
         Width           =   1575
      End
      Begin VB.CommandButton cmdStoreY 
         Caption         =   "storeY"
         Height          =   495
         Left            =   210
         TabIndex        =   13
         Top             =   4710
         Width           =   675
      End
      Begin VB.TextBox txtXdisplay 
         Height          =   315
         Left            =   960
         TabIndex        =   11
         Top             =   4215
         Width           =   1605
      End
      Begin VB.CommandButton cmdGetX 
         Caption         =   "getX"
         Height          =   495
         Left            =   210
         TabIndex        =   10
         Top             =   4110
         Width           =   675
      End
      Begin VB.TextBox txtTestValue 
         Height          =   315
         Left            =   2880
         TabIndex        =   8
         Text            =   "10"
         Top             =   2370
         Width           =   1305
      End
      Begin VB.TextBox txtFieldName 
         Height          =   315
         Left            =   2925
         TabIndex        =   5
         Text            =   "Midnight_Depth"
         Top             =   1095
         Width           =   1365
      End
      Begin VB.TextBox txtTableName 
         Height          =   315
         Left            =   2940
         TabIndex        =   4
         Text            =   "Morning_Report_Table"
         Top             =   510
         Width           =   1365
      End
      Begin VB.CommandButton cmdLoadUOM 
         Caption         =   "Load uom_old"
         Height          =   405
         Left            =   240
         TabIndex        =   3
         Top             =   300
         Width           =   1305
      End
      Begin VB.Label Label5 
         Caption         =   "Unit Category"
         Height          =   315
         Left            =   2850
         TabIndex        =   32
         Top             =   2940
         Width           =   1305
      End
      Begin VB.Label Label4 
         Caption         =   "Input Unit"
         Height          =   315
         Left            =   2910
         TabIndex        =   28
         Top             =   1470
         Width           =   1305
      End
      Begin VB.Label lblYunit 
         Height          =   315
         Left            =   2580
         TabIndex        =   15
         Top             =   4860
         Width           =   645
      End
      Begin VB.Label lblXunit 
         Height          =   315
         Left            =   2640
         TabIndex        =   12
         Top             =   4080
         Width           =   645
      End
      Begin VB.Label Label3 
         Caption         =   "Test Value"
         Height          =   375
         Left            =   2880
         TabIndex        =   9
         Top             =   2100
         Width           =   825
      End
      Begin VB.Label Label2 
         Caption         =   "Field Name"
         Height          =   315
         Left            =   2925
         TabIndex        =   7
         Top             =   825
         Width           =   1305
      End
      Begin VB.Label Label1 
         Caption         =   "Table Name"
         Height          =   315
         Left            =   2970
         TabIndex        =   6
         Top             =   210
         Width           =   1305
      End
   End
   Begin VB.CheckBox chkProgrammer 
      Caption         =   "Programmer?"
      Height          =   285
      Left            =   360
      TabIndex        =   18
      Top             =   180
      Value           =   1  'Checked
      Width           =   1455
   End
   Begin VB.CommandButton cmdHandy 
      Caption         =   "Handy Conversion"
      Height          =   705
      Left            =   2385
      TabIndex        =   1
      Top             =   765
      Width           =   2205
   End
   Begin VB.CommandButton cmdChangeUnits 
      Caption         =   "Change Units"
      Height          =   705
      Left            =   2385
      TabIndex        =   0
      Top             =   0
      Width           =   2205
   End
End
Attribute VB_Name = "frmTest_Geol_UOM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim cu As Object




Private Sub cmdCalcFromSI_Click()
Dim myvalue As Variant
  
  On Error GoTo err_handler

  
  txtCalcFromSI = "" & cu.calcfromsi(txtTableName, txtFieldName, txtTestValue, txtInputUnit) _
    & " " & cu.fromsiLabel
  txtUnitCategory = cu.fromsicategory
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox Err.Description
  Resume exit_sub
End Sub

Private Sub cmdCalcsi_Click()
Dim myvalue As Variant
  
  On Error GoTo err_handler

  
  txtCalcsi = "" & cu.calcsi(txtTableName, txtFieldName, txtTestValue, txtInputUnit) _
    & " " & cu.Label
  txtUnitCategory = cu.category
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox Err.Description
  Resume exit_sub
End Sub


Private Sub cmdChangeUnits_Click()
  
  Dim changeUOM As ChangeUnits
  Dim strConn As String
  Dim sMsg As String
  
  
  Set changeUOM = New ChangeUnits
  
  
' Get database connection string.
  App.Title = "R-Web SQL"
  OpenSettingsRS
  strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
  If strConn = "" Then
     sMsg = "There is no connection established for the R-Web database."
     MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
     CloseSettingsRS
     Exit Sub
  End If
  
  
  
  changeUOM.ConnectionString = strConn
  
  changeUOM.UserLevel = IIf(chkProgrammer.Value = 1, 99, 2)
  changeUOM.ChangeUnits
  
  If changeUOM.ErrorNumber <> 0 Then
    MsgBox changeUOM.ErrorMsg
  End If
  
  txtDisplayUnit = changeUOM.DisplayUnit
  Set changeUOM = Nothing
  
End Sub

Private Sub cmdFetchUnits_Click()
  Dim CategoryUnits As Variant
  Dim i As Long
  
  CategoryUnits = cu.units(txtTableName, txtFieldName)
  txtUnitCategory = cu.category
  List1.Clear
  
  For i = LBound(CategoryUnits) To UBound(CategoryUnits)
    List1.AddItem CategoryUnits(i)
  Next
  
  
End Sub

Private Sub cmdGetX_Click()
  On Error GoTo err_handler

  txtXdisplay = cu.getX(txtTableName, txtFieldName, txtTestValue)
  lblXunit.Caption = cu.Label
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox Err.Description
  Resume exit_sub
  
End Sub

Private Sub cmdHandy_Click()
  
  Dim HandyUOM As HandyConversion
  Dim strConn As String
  Dim sMsg As String
  
  
  Set HandyUOM = New HandyConversion
  
  
' Get database connection string.
  App.Title = "R-Web SQL"
  OpenSettingsRS
  strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
  If strConn = "" Then
     sMsg = "There is no connection established for the R-Web database."
     MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
     CloseSettingsRS
     Exit Sub
  End If
  
  
  
  HandyUOM.ConnectionString = strConn
  HandyUOM.HandyConversion
  
  If HandyUOM.ErrorNumber <> 0 Then
    MsgBox HandyUOM.ErrorMsg
  End If
  
  Set HandyUOM = Nothing
  
End Sub




Private Sub cmdLoadUOM_Click()
  Set cu = New uom
  cu.Load
  chkLoaded.Value = 1
End Sub

Private Sub cmdLoadUOM3_Click()
Dim sconn As String

Set cu = New uom
'sconn = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=STENSRV2;" _
  & "User ID=sa;Initial Catalog=RWEB;Data Provider=SQLOLEDB.1"
sconn = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=(local);" _
  & "User ID=sa;password=sa;Initial Catalog=RWEB_JKT;Data Provider=SQLOLEDB.1"
cu.ConnectionString = sconn
'cu.DisplayUnit = "?"
cu.Load
chkLoaded.Value = 1
End Sub

Private Sub cmdLoadUOMSI_Click()
Dim sconn As String

'sconn = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=STENSRV2;" _
  & "User ID=sa;Initial Catalog=RWEB;Data Provider=SQLOLEDB.1"
sconn = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=(local);" _
  & "User ID=sa;password=sa;Initial Catalog=RWEB_JKT;Data Provider=SQLOLEDB.1"


Set cu = New uomsi
cu.Load sconn
chkLoaded.Value = 1
End Sub

Private Sub cmdStoreY_Click()
  Dim myvalue As Variant
  
  On Error GoTo err_handler

  
  
  txtStoreY = "" & cu.storeY(txtTableName, txtFieldName, txtXdisplay)
  lblYunit.Caption = cu.Label
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox Err.Description
  Resume exit_sub
End Sub

Private Sub cmdUnloadUOM_Click()
  
  Set cu = Nothing
  
  lblXunit.Caption = ""
  lblYunit.Caption = ""
  txtStoreY = ""
  txtXdisplay = ""
  chkLoaded.Value = 0
  
End Sub

Private Sub cmdUOM_New_Click()
Set cu = New uom
cu.Load
chkLoaded.Value = 1
End Sub

Private Sub Command1_Click()
  txtLabel = cu.Label(txtTableName, txtFieldName)
End Sub

Private Sub Command2_Click()
  Dim tStart As Date
  Dim tFinish As Date
  Dim i As Integer
  Dim X As Variant
  Dim l As String
  
  Text1 = ""
  tStart = Now
  For i = 1 To 1000
    X = cu.getX(txtTableName, txtFieldName, txtTestValue)
    l = cu.Label(txtTableName, txtFieldName)
 '  l = cu.Label
  Next
  tFinish = Now
  Text1 = DateDiff("s", tStart, tFinish)
  
  
End Sub

Private Sub Command3_Click()

End Sub
