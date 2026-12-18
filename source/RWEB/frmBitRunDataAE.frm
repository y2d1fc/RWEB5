VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmBitRunDataAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bit Run Data Add/Edit"
   ClientHeight    =   7395
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10380
   HelpContextID   =   5
   Icon            =   "frmBitRunDataAE.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7395
   ScaleWidth      =   10380
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnAutoQry 
      Caption         =   "&Auto Query"
      Height          =   375
      Left            =   240
      TabIndex        =   59
      Top             =   6840
      Width           =   1455
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3750
      TabIndex        =   57
      Top             =   6840
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   5070
      TabIndex        =   58
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Frame fraBitData 
      Caption         =   "Bit Run Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6585
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   10095
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   2
         Top             =   330
         Width           =   3015
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   1
         Left            =   6900
         TabIndex        =   10
         Top             =   330
         Width           =   3015
      End
      Begin MSComCtl2.DTPicker dtpDateOut 
         Height          =   285
         Left            =   6900
         TabIndex        =   16
         Top             =   1440
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         Format          =   65929219
         CurrentDate     =   37510
      End
      Begin MSComCtl2.DTPicker dtpDateIn 
         Height          =   285
         Left            =   1680
         TabIndex        =   8
         Top             =   1500
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   503
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd-MMM-yyyy HH:mm"
         Format          =   65929219
         CurrentDate     =   37488
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   18
         Left            =   8400
         TabIndex        =   54
         Top             =   4020
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   17
         Left            =   8400
         TabIndex        =   52
         Top             =   3660
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   16
         Left            =   8400
         TabIndex        =   50
         Top             =   3300
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   15
         Left            =   4920
         TabIndex        =   42
         Top             =   4020
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   14
         Left            =   4920
         TabIndex        =   40
         Top             =   3660
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   13
         Left            =   4920
         TabIndex        =   38
         Top             =   3300
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   12
         Left            =   8400
         TabIndex        =   48
         Top             =   2940
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   11
         Left            =   8400
         TabIndex        =   46
         Top             =   2580
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   10
         Left            =   8400
         TabIndex        =   44
         Top             =   2220
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   9
         Left            =   4920
         TabIndex        =   36
         Top             =   2940
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   8
         Left            =   4920
         TabIndex        =   34
         Top             =   2580
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   7
         Left            =   4920
         TabIndex        =   32
         Top             =   2220
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   6
         Left            =   1380
         TabIndex        =   28
         Top             =   4020
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   5
         Left            =   1380
         TabIndex        =   26
         Top             =   3660
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   4
         Left            =   1380
         TabIndex        =   24
         Top             =   3300
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   3
         Left            =   1380
         TabIndex        =   30
         Top             =   4410
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   2
         Left            =   1380
         TabIndex        =   22
         Top             =   2940
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   1425
         Index           =   6
         Left            =   1410
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   56
         Top             =   4920
         Width           =   8475
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   5
         Left            =   6900
         TabIndex        =   14
         Top             =   1080
         Width           =   3015
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   4
         Left            =   1680
         TabIndex        =   6
         Top             =   1080
         Width           =   3015
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   3
         Left            =   6900
         TabIndex        =   12
         Top             =   720
         Width           =   3015
      End
      Begin VB.TextBox txtBitRunText 
         Height          =   285
         Index           =   2
         Left            =   1680
         TabIndex        =   4
         Top             =   720
         Width           =   3015
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   1
         Left            =   1380
         TabIndex        =   20
         Top             =   2580
         Width           =   1500
      End
      Begin VB.TextBox txtBitRunData 
         Height          =   285
         Index           =   0
         Left            =   1380
         TabIndex        =   18
         Top             =   2220
         Width           =   1500
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Run Number"
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   390
         Width           =   1500
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Manufacturer"
         Height          =   285
         Index           =   1
         Left            =   5280
         TabIndex        =   9
         Top             =   390
         Width           =   1500
      End
      Begin VB.Label lblDateOut 
         Alignment       =   1  'Right Justify
         Caption         =   "Date / Time Out"
         Height          =   285
         Left            =   5310
         TabIndex        =   15
         Top             =   1470
         Width           =   1500
      End
      Begin VB.Label lblDateIn 
         Alignment       =   1  'Right Justify
         Caption         =   "Date / Time In"
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   1500
         Width           =   1500
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Avg SPP (x)"
         Height          =   255
         Index           =   18
         Left            =   6660
         TabIndex        =   53
         Top             =   4020
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Max SPP (x)"
         Height          =   255
         Index           =   17
         Left            =   6660
         TabIndex        =   51
         Top             =   3660
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Min SPP (x)"
         Height          =   255
         Index           =   16
         Left            =   6660
         TabIndex        =   49
         Top             =   3300
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Avg Flow Rate (x)"
         Height          =   255
         Index           =   15
         Left            =   2730
         TabIndex        =   41
         Top             =   4050
         Width           =   2175
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Flow Rate (x)"
         Height          =   255
         Index           =   14
         Left            =   2700
         TabIndex        =   39
         Top             =   3690
         Width           =   2205
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Min Flow Rate (x)"
         Height          =   255
         Index           =   13
         Left            =   2520
         TabIndex        =   37
         Top             =   3330
         Width           =   2355
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Avg Torque (x)"
         Height          =   255
         Index           =   12
         Left            =   6600
         TabIndex        =   47
         Top             =   2970
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Max Torque (x)"
         Height          =   255
         Index           =   11
         Left            =   6600
         TabIndex        =   45
         Top             =   2610
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Min Torque (x)"
         Height          =   255
         Index           =   10
         Left            =   6600
         TabIndex        =   43
         Top             =   2250
         Width           =   1695
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Avg WOB (x)"
         Height          =   255
         Index           =   9
         Left            =   2760
         TabIndex        =   35
         Top             =   3000
         Width           =   2115
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Max WOB (x)"
         Height          =   255
         Index           =   8
         Left            =   2970
         TabIndex        =   33
         Top             =   2640
         Width           =   1905
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Min WOB (x)"
         Height          =   255
         Index           =   7
         Left            =   2940
         TabIndex        =   31
         Top             =   2280
         Width           =   1935
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Avg ROP (x)"
         Height          =   255
         Index           =   6
         Left            =   150
         TabIndex        =   27
         Top             =   4050
         Width           =   1200
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Max ROP (x)"
         Height          =   255
         Index           =   5
         Left            =   150
         TabIndex        =   25
         Top             =   3690
         Width           =   1200
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Min ROP (x)"
         Height          =   255
         Index           =   4
         Left            =   150
         TabIndex        =   23
         Top             =   3330
         Width           =   1200
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Number of Jets"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   29
         Top             =   4440
         Width           =   1185
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Depth Out (x)"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   21
         Top             =   2970
         Width           =   1200
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Comments"
         Height          =   255
         Index           =   6
         Left            =   150
         TabIndex        =   55
         Top             =   4920
         Width           =   1080
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Grading (IADC)"
         Height          =   285
         Index           =   5
         Left            =   5280
         TabIndex        =   13
         Top             =   1110
         Width           =   1500
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "IADC Bit Code"
         Height          =   285
         Index           =   4
         Left            =   120
         TabIndex        =   5
         Top             =   1140
         Width           =   1500
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Name"
         Height          =   285
         Index           =   3
         Left            =   5190
         TabIndex        =   11
         Top             =   780
         Width           =   1560
      End
      Begin VB.Label lblBitRunText 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Type"
         Height          =   285
         Index           =   2
         Left            =   120
         TabIndex        =   3
         Top             =   780
         Width           =   1500
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Depth In (x)"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   2610
         Width           =   1200
      End
      Begin VB.Label lblBitRunData 
         Alignment       =   1  'Right Justify
         Caption         =   "Bit Size (x)"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   2250
         Width           =   1200
      End
   End
End
Attribute VB_Name = "frmBitRunDataAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       If condition base on setting

Private cu As PDSIUOM.UOM
Public mvarBitID As String
Private DataChanged As Boolean
Private mvarHoleID As String
Private aFieldDataNames() As String
Private aFieldTextNames() As String

'20151008 Erwin , 8 Oktober 2015
'Modify show BitSize at form , in fraction

'20151008 Erwin
'Modify by Erwin, show BitSize in fraction

Private Sub btnAutoQry_Click()
   'AutoQuery
   '==========
   
   Dim sValidate As String
Dim i As Long
Dim sNAmes As Variant
Dim sTopDepth As Single
Dim sBottomDepth As Single
Dim rs As ADODB.Recordset
Dim sSql As String

   On Error Resume Next
    
   sNAmes = Array("Depth In", "Depth Out")
   
   sValidate = ""
   
   ' Fields 0-1 are mandatory
   For i = 1 To 2
      If Not (Len(txtBitRunData(i).Text) > 0) Then
         'tabGas.Tab = 0
         sValidate = sNAmes(i) & VMANDATORY
         Call MoveToTextBox(txtBitRunData(i))
         GoTo ValidationError
      End If
   Next i
   
   ' Fields (0-1) are doubles
   For i = 1 To 2
      If Not (IsValidDouble(txtBitRunData(i).Text)) Or Len(txtBitRunData(i).Text) = 0 Then
         'tabGas.Tab = 0
         sValidate = sNAmes(i) & VNOTDOUBLE
         Call MoveToTextBox(txtBitRunData(i))
         GoTo ValidationError
      End If
   Next i
   
   
   'Set up the screen
   Screen.MousePointer = vbHourglass
'   Load frmGasData
'   If frmGasData.RetVal = vbCancel Then
'      Unload frmGasData
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
'   Else
'      'Call frmCuttingsHeader.Initialise(False, False)  ## see comment above
'      Screen.MousePointer = vbDefault
'      ShowStatus ("Ready")
'      frmGasData.Show vbModal
'   End If
   
   'sSQL = "SELECT LagDepthMD,TotalGas,C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
   
'   'AS-20140819: add SumInversedROP, MinDepth and MaxDepth columns
'   sSql = "SELECT MIN(ROP) AS MinROP, MAX(ROP) AS MaxROP, SUM(ROP) AS SumROP, COUNT(DepthMD) AS NumRecs" ',C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
'   sSql = sSql & ", MIN(Torque) AS MinTorque, MAX(Torque) AS MaxTorque, SUM(Torque) AS SumTorque "
'   sSql = sSql & ", MIN(WOB) AS MinWOB, MAX(WOB) AS MaxWOB, SUM(WOB) AS SumWOB "
'   sSql = sSql & ", MIN(FlowRate) AS MinFlowRate, MAX(FlowRate) AS MaxFlowRate, SUM(FlowRate) AS SumFlowRate "
'   sSql = sSql & ", MIN(SPP) AS MinSPP, MAX(SPP) AS MaxSPP, SUM(SPP) AS SumSPP "
'   sSql = sSql & ", SUM(1/ROP) AS SumInversedROP, MIN(DepthMD) as MinDepth, Max(DepthMD) as MaxDepth "
'   sSql = sSql & " FROM tblMLData " _
'      & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
'   'szSQL = szSQL & " AND TotalGas>=0"
'   sTopDepth = Format(txtBitRunData(1).Text, "0.00") 'vDepth, "0.00")
'   sTopDepth = cu.storeY("tblMLData", "DepthMD", txtBitRunData(1).Text)
'   'Add factor to catch depth
'   sTopDepth = sTopDepth - 0.01
'   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
'     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
'   sBottomDepth = Format(txtBitRunData(2).Text, "0.00")  'vDepth, "0.00")
'   sBottomDepth = cu.storeY("tblMLData", "DepthMD", txtBitRunData(2).Text)
'   'Add factor to catch depth
'   sBottomDepth = sBottomDepth + 0.01
'   sSql = sSql & " AND (DepthMD >= " & sTopDepth & " AND DepthMD <= " & sBottomDepth & ")"
'   'szSQL = szSQL & "ORDER BY LagDepthMD "
   
   
   'AS-20140819: add SumInversedROP, MinDepth and MaxDepth columns
   sSql = "SELECT MIN(ROP) AS MinROP, MAX(ROP) AS MaxROP, SUM(ROP) AS SumROP, COUNT(DepthMD) AS NumRecs" ',C1,C2,C3,iC4,nC4,iC5,nC5,C6 "
   sSql = sSql & ", MIN(Torque) AS MinTorque, MAX(Torque) AS MaxTorque, SUM(Torque) AS SumTorque "
   sSql = sSql & ", MIN(WOB) AS MinWOB, MAX(WOB) AS MaxWOB, SUM(WOB) AS SumWOB "
   sSql = sSql & ", MIN(FlowRate) AS MinFlowRate, MAX(FlowRate) AS MaxFlowRate, SUM(FlowRate) AS SumFlowRate "
   sSql = sSql & ", MIN(SPP) AS MinSPP, MAX(SPP) AS MaxSPP, SUM(SPP) AS SumSPP "
   sSql = sSql & ", SUM(1/CASE WHEN ROP = 0 THEN 1 ELSE ROP END) AS SumInversedROP, MIN(DepthMD) as MinDepth, Max(DepthMD) as MaxDepth "
   sSql = sSql & " FROM tblMLData " _
      & " WHERE HoleId = " & SqlChar(Current.Well.HoleID)
   'szSQL = szSQL & " AND TotalGas>=0"
   sTopDepth = Format(txtBitRunData(1).Text, "0.00") 'vDepth, "0.00")
   sTopDepth = cu.storeY("tblMLData", "DepthMD", txtBitRunData(1).Text)
   'Add factor to catch depth
   sTopDepth = sTopDepth - 0.01
   'vDepth = cu.storeY("Cuttings_Description_Header_Table", _
     "Interval_Bottom_Depth", frmGasAE.txtGas(1).Text)
   sBottomDepth = Format(txtBitRunData(2).Text, "0.00")  'vDepth, "0.00")
   sBottomDepth = cu.storeY("tblMLData", "DepthMD", txtBitRunData(2).Text)
   'Add factor to catch depth
   sBottomDepth = sBottomDepth + 0.01
   sSql = sSql & " AND (DepthMD >= " & sTopDepth & " AND DepthMD <= " & sBottomDepth & ")"
   'szSQL = szSQL & "ORDER BY LagDepthMD "
   
   Set rs = Nothing
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Cuttings.Properties("Update Criteria") = adCriteriaKey
   Set rs.ActiveConnection = Nothing
   'rs_Cuttings("Interval_Top_Depth").Properties("Optimize") = True
   RWEB_Close
    
              
   On Error GoTo err_handler
   If rs.State = adStateOpen Then
      If rs.RecordCount = 0 Then
         MsgBox "No records between " & txtBitRunData(1).Text _
            & " and " & txtBitRunData(2).Text, vbInformation + vbOK, "No Data"
         GoTo exit_sub
      End If
   
   
      'AS-20140819: change formula for average ROP calculation
      Dim dblAvgROP As Double
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       If condition base on setting
'-------------------------------------------------------------------------------
      If mdiGeois.mnuFileROPStandard.CHECKED Then
         'old formula:
         dblAvgROP = rs.fields("SumROP").value / rs.fields("NumRecs").value
      Else
         If mdiGeois.mnuFileROPOvertime.CHECKED Then
            'new formula:
            dblAvgROP = (rs.fields("MaxDepth").value - rs.fields("MinDepth").value) / rs.fields("SumInversedROP").value
         End If
      End If
      'ROP
      txtBitRunData(4).Text = Format(cu.getX("tblMLData", "ROP", rs.fields("MinROP").value), "0.00")
      txtBitRunData(5).Text = Format(cu.getX("tblMLData", "ROP", rs.fields("MaxROP").value), "0.00")
      txtBitRunData(6).Text = Format(cu.getX("tblMLData", "ROP", dblAvgROP), "0.00")
      
      'WOB
      txtBitRunData(7).Text = Format(cu.getX("tblMLData", "WOB", rs.fields("MinWOB").value), "0.00")
      txtBitRunData(8).Text = Format(cu.getX("tblMLData", "WOB", rs.fields("MaxWOB").value), "0.00")
      txtBitRunData(9).Text = Format(cu.getX("tblMLData", "WOB", rs.fields("SumWOB").value) / rs.fields("NumRecs").value, "0.00")
    
      'FlowRate
      txtBitRunData(13).Text = Format(cu.getX("tblMLData", "FlowRate", rs.fields("MinFlowRate").value), "0.00")
      txtBitRunData(14).Text = Format(cu.getX("tblMLData", "FlowRate", rs.fields("MaxFlowRate").value), "0.00")
      txtBitRunData(15).Text = Format(cu.getX("tblMLData", "FlowRate", rs.fields("SumFlowRate").value) / rs.fields("NumRecs").value, "0.00")
      
      'Torque
      txtBitRunData(10).Text = Format(cu.getX("tblMLData", "Torque", rs.fields("MinTorque").value), "0.00")
      txtBitRunData(11).Text = Format(cu.getX("tblMLData", "Torque", rs.fields("MaxTorque").value), "0.00")
      txtBitRunData(12).Text = Format(cu.getX("tblMLData", "Torque", rs.fields("SumTorque").value) / rs.fields("NumRecs").value, "0.00")
    
      'SPP
      txtBitRunData(16).Text = Format(cu.getX("tblMLData", "SPP", rs.fields("MinSPP").value), "0.00")
      txtBitRunData(17).Text = Format(cu.getX("tblMLData", "SPP", rs.fields("MaxSPP").value), "0.00")
      txtBitRunData(18).Text = Format(cu.getX("tblMLData", "SPP", rs.fields("SumSPP").value) / rs.fields("NumRecs").value, "0.00")
    
    
   Else
      MsgBox "No records between " & txtBitRunData(1).Text _
         & " and " & txtBitRunData(2).Text, vbInformation + vbOK, "No Data"
      GoTo exit_sub
   End If
   
'   sString = sString & frmMorning.sReportText
'
'   i = txtInt(6).SelStart
'   sOld = txtInt(6).Text
'   txtInt(6).Text = Left$(sOld, i) & _
'   sString & _
'   Mid$(sOld, i + 1, Len(sOld))
   
ValidationError:

exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".AutoQuery"
   Resume exit_sub

End Sub

Private Sub btnCancel_Click()
    
    If DataChanged Then
        If MsgBox("Changes have been made.  Do you want to lose the changes?", vbQuestion + vbYesNo, "Lose Changes") = vbNo Then
            GoTo exit_sub
        End If
    End If
        
    Screen.MousePointer = vbHourglass
    
    mvarBitID = ""
    Unload Me

    
exit_sub:
    Screen.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnCancel_Click"
    Resume exit_sub
    
End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim strBitSize As String
Dim dblBitSize As Double
    On Error GoTo err_handler
    
     Screen.MousePointer = vbHourglass

    'If no changes then just unload form
    If Len(mvarBitID) > 0 Then
        If Not DataChanged Then
            Unload Me
            GoTo exit_sub
        End If
    End If
    'Changes made - validate
     'Validate all the Double Fields
     
     '20151008 Erwin , 8 Oktober 2015
     'Modify show BitSize at form , in fraction
     strBitSize = txtBitRunData(0).Text
     dblBitSize = FractionToDouble(strBitSize)
     txtBitRunData(0).Text = CStr(dblBitSize)
     For i = 1 To 18
        If Not IsValidDouble(txtBitRunData(i).Text) Then
            MsgBox "Data must be empty or a valid number.", vbOK, "Input Error"
            txtBitRunData(i).SetFocus
            GoTo exit_sub
        End If
    Next i
    
    If Not IsDate(dtpDateIn.value) And Not IsNull(dtpDateIn.value) Then
        MsgBox "Problem Date must be be a valid date.", vbOK, "Input Error"
        dtpDateIn.SetFocus
    End If
    If Not IsDate(dtpDateOut.value) And Not IsNull(dtpDateOut.value) Then
        MsgBox "Problem Date must be be a valid date.", vbOK, "Input Error"
        dtpDateIn.SetFocus
    End If
    'All ok - now save as new record
    SaveBitData
    
    Unload Me
    
    
exit_sub:
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
    Resume exit_sub
End Sub

Private Sub dtpDateIn_Change()
    DataChanged = True
    dtpDateIn.DataChanged = True
End Sub

Private Sub dtpDateOut_Change()
    DataChanged = True
    dtpDateOut.DataChanged = True
End Sub

Private Sub dtpDateOut_Click()
    DataChanged = True
    dtpDateOut.DataChanged = True
End Sub


Private Sub Form_Load()
Dim sCap As String
Dim i As Integer
Dim aFieldDataNames As Variant
Dim aFieldTextNames As Variant

   FontFormControls Me
   
    frmBitRunDataAE.mvarBitID = ""
    Screen.MousePointer = vbHourglass
    If mvarBitID <> "" Then
        InitializeAdd
    Else
        'InitializeEdit
    End If
    'Setup array of field names for the numerica data types
    aFieldDataNames = Array("BitSize", "DepthIn", "DepthOut", "No_Jets", "Min_ROP", "Max_ROP", _
                            "Avg_ROP", "Min_WOB", "Max_WOB", "Avg_WOB", "Min_Torq", "Max_Torq", "Avg_Torq", _
                            "Min_FlowRate", "Max_FlowRate", "Avg_FlowRate", "Min_SPP", "Max_SPP", "Avg_SPP")
    
    'Setup array of field names for the string data types
    aFieldTextNames = Array("BitRunNo", "BitMaker", "BitType", "BitName", "BitCode", "IADC_BitGrade", "Comments")
    
    'Do Control conversion to user units of measure
    Set cu = New PDSIUOM.UOM
    cu.connectionString = cnRweb.connectionString
    cu.Load cu.connectionString, Cur_DisplayUnit
    For i = 0 To 18
        If i <> 3 Then
            sCap = lblBitRunData(i).Caption
            lblBitRunData(i).Caption = Mid(sCap, 1, InStr(sCap, "(x")) & cu.Label("BitRunData", CStr(aFieldDataNames(i))) & Mid(sCap, InStr(sCap, "(x") + 2)
        End If
    Next i
   
    DataChanged = False
    dtpDateIn.value = Now()
    dtpDateOut.value = Now()
    dtpDateOut.value = Null
    
    ' If form open in view only mode disable all controls
'    If mvarMode = C_MODE_VIEW Then
'        Frame1.Enabled = False
'        Frame3.Enabled = False
'        Frame4.Enabled = False
'        'Cannot disable Frame 2 - Has Tab Control to view info in it
'        txtProblemTitle.Enabled = False
'        txtFollowUpResults.Enabled = False
'        txtImmediateCause.Enabled = False
'        txtProblemDesc.Enabled = False
'        txtRootCause.Enabled = False
'        txtSolutionApplied.Enabled = False
'    End If
    
    If mvarBitID <> "" Then
        LoadBitData
    End If
    
   'Set Security
   LockFormControls Me, "BITDATA"
   btnCancel.Enabled = True
   
    Screen.MousePointer = vbDefault
End Sub

Private Sub InitializeAdd()
    Dim i As Integer
    
    'Reset all Text Boxes to nothing.
    'Loop through the controls
    'Reset all Text type controls
    For i = 0 To 6
        txtBitRunText(i) = ""
    Next i
    For i = 0 To 18
        txtBitRunData(i) = ""
    Next i
    'dtpDateOut.Value = Null
End Sub


Private Sub LoadBitData()
    Dim sSql As String
    Dim rs As ADODB.Recordset
    Dim i As Integer
    Dim X As Variant
    Dim fld As ADODB.Field
    Dim aFieldDataNames() As Variant
    Dim aFieldTextNames() As Variant
    Dim strBitSize As String
    Dim dblBitSize As Double
    On Error GoTo err_handler
        
    If mvarBitID = "" Then Exit Sub
    aFieldDataNames = Array("BitSize", "DepthIn", "DepthOut", "No_Jets", "Min_ROP", "Max_ROP", _
                            "Avg_ROP", "Min_WOB", "Max_WOB", "Avg_WOB", "Min_Torq", "Max_Torq", "Avg_Torq", _
                            "Min_FlowRate", "Max_FlowRate", "Avg_FlowRate", "Min_SPP", "Max_SPP", "Avg_SPP")
                            
    aFieldTextNames = Array("BitRunNo", "BitMaker", "BitType", "BitName", "BitCode", "IADC_BitGrade", "Comments")
    
    sSql = "SELECT BitRun_ID, Well_ID, Hole_ID, SeqNo, BitRunNo, BitSize, DateIn," & _
           " DateOut, BitName, BitMaker, BitCode, BitType, DepthIn, DepthOut," & _
           " No_Jets, Min_ROP, Max_ROP, Avg_ROP, Min_WOB, Max_WOB," & _
           " Avg_WOB, Min_Torq, Max_Torq, Avg_Torq, Min_FlowRate, Max_FlowRate," & _
           " Avg_FlowRate, Min_SPP, Max_SPP, Avg_SPP, IADC_BitGrade, Comments" & _
           " FROM (BitRunData INNER JOIN tblSideTrack ON BitRunData.Hole_ID = tblSideTrack.HoleID) " & _
           " WHERE (BitRunData.BitRun_ID = " & SqlChar(mvarBitID) & ")" & _
           " ORDER BY BitRunData.BitRunNo, BitRunData.DateIn"
    RWEB_Open
    
    Set rs = New ADODB.Recordset
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If Not rs.EOF Then
        
        For i = 0 To 18
            If i <> 3 Then
                Set fld = rs.fields(CStr(aFieldDataNames(i)))
                X = cu.getX("BitRunData", fld.Name, fld.value)
                If i <> 0 Then
                  txtBitRunData(i).Text = IIf(IsNull(X), "", Format(X, "0.0"))
                Else
                  txtBitRunData(i).Text = IIf(IsNull(X), "", Format(X, "0.0000000"))
                End If
                txtBitRunData(i).DataChanged = False
            Else
                Set fld = rs.fields(CStr(aFieldDataNames(i)))
                txtBitRunData(i).Text = IIf(IsNull(fld), "", fld.value)
                txtBitRunData(i).DataChanged = False
            End If
        Next i
        For i = 0 To 6
            Set fld = rs.fields(CStr(aFieldTextNames(i)))
            txtBitRunText(i).Text = IIf(IsNull(fld), "", fld.value)
            txtBitRunText(i).DataChanged = False
        Next i
        '20151008 Erwin
        'Modify by Erwin, show BitSize in fraction
        dblBitSize = CDbl(txtBitRunData(0).Text)
        txtBitRunData(0).Text = DoubleToFraction(dblBitSize)
        dtpDateIn.value = rs.fields("DateIn").value
        dtpDateOut.value = rs.fields("DateOut").value
        dtpDateIn.DataChanged = False
        dtpDateOut.DataChanged = False
        
'''''''''        If Not IsNull(rs.Fields("LLImpactOnOpsID").Value) Then
'''''''''            optImpact(rs.Fields("LLImpactOnOpsID").Value) = 1
'''''''''        End If
'''''''''
'''''''''        If Not IsNull(rs.Fields("LLFollowUpRequired").Value) Then
'''''''''            chkFollowUp.Value = IIf(rs.Fields("LLFollowUpRequired").Value, 1, 0)
'''''''''            chkFollowUp.DataChanged = False
'''''''''        End If
'''''''''
'''''''''        dtpDateCompleted.Value = rs.Fields("LLCompletionDate").Value
'''''''''        chkFollowUp.Enabled = IsNull(dtpDateCompleted.Value)
'''''''''        dtpDateCompleted.DataChanged = False
'''''''''
'''''''''        txtProblemDesc.Text = rs.Fields("LLProblemDesc").Value
'''''''''        txtProblemDesc.DataChanged = False
'''''''''        txtSolutionApplied.Text = rs.Fields("LLSolutionApplied").Value
'''''''''        txtSolutionApplied.DataChanged = False
'''''''''        txtFollowUpResults.Text = rs.Fields("LLFollowUpResults").Value
'''''''''        txtFollowUpResults.DataChanged = False
'''''''''
'''''''''        sFTAuto = IIf(IsNull(rs.Fields("LLFTAuto").Value), "", rs.Fields("LLFTAuto").Value)
'''''''''        txtImmediateCause.Text = rs.Fields("LLImmediateCause").Value
'''''''''        txtImmediateCause.DataChanged = False
'''''''''        txtRootCause.Text = rs.Fields("LLRootCause").Value
'''''''''        txtRootCause.DataChanged = False
'''''''''        txtProblemTitle.Text = rs.Fields("LLProblemTitle").Value
'''''''''        txtProblemTitle.DataChanged = False
'''''''''
'''''''''        'Locate current formation
'''''''''        FoundFormAndUserSet = False
'''''''''        If Xformation.UpperBound(1) > 1 And Len(sFTAuto) > 0 Then
'''''''''            i = Xformation.Find(1, 0, sFTAuto)
'''''''''            If i >= 0 Then
'''''''''                Do
'''''''''                    If Xformation(i, 7) = rs.Fields("UserSetId").Value Then
'''''''''                        FoundFormAndUserSet = True
'''''''''                        tdbgFormation.Bookmark = i
'''''''''                    End If
'''''''''                Loop While (Not FoundFormAndUserSet And i >= 0)
'''''''''            End If
'''''''''        End If
        
'''        If FoundFormAndUserSet Then
'''            txtFormation.Text = Xformation(i, 1)
'''            UserSetID = rs.Fields("UserSetId").Value
'''        Else
'''            txtFormation.Text = "<None>"
'''        End If
'''        txtFormation.DataChanged = False
'''
'''        tmpPrimaryId = rs.Fields("CatID").Value
'''        tmpMainId = rs.Fields("CatMainID").Value
'''        tmpMinorId = rs.Fields("LLCatMinorID").Value
'''
'''        For i = 0 To UBound(PrimaryArr)
'''            If PrimaryArr(i) = tmpPrimaryId Then
'''                cboPrimaryCat.ListIndex = i
'''                Exit For
'''            End If
'''        Next i
'''        For i = 0 To UBound(MainArr)
'''            If MainArr(i) = tmpMainId Then
'''                lstMainCat.ListIndex = i
'''                Exit For
'''            End If
'''        Next i
'''        For i = 0 To UBound(MinorArr)
'''            If MinorArr(i) = tmpMinorId Then
'''                lstMinorCat.ListIndex = i
'''                Exit For
'''            End If
'''        Next i
'''        cboPrimaryCat.DataChanged = False
'''        lstMainCat.DataChanged = False
'''        lstMinorCat.DataChanged = False
    End If

    DataChanged = False
    
    If Not rs.State = adStateClosed Then rs.Close
    

exit_sub:
    If Not rs Is Nothing Then
        If rs.State <> adStateClosed Then rs.Close
    End If
   RWEB_Close
     
    Set rs = Nothing
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadLessonLearnt"
    Resume exit_sub
End Sub

Private Sub SaveBitData()
    Dim sSql As String
    Dim rs As ADODB.Recordset
    Dim aBitData() As Variant
    Dim numitems As Integer
    Dim aConData(20) As Variant
    Dim i As Integer
    Dim BitSize As Double
    On Error GoTo err_handler
    aBitData = Array("BitSize", "DepthIn", "DepthOut", "No_Jets", "Min_ROP", "Max_ROP", _
                            "Avg_ROP", "Min_WOB", "Max_WOB", "Avg_WOB", "Min_Torq", "Max_Torq", "Avg_Torq", _
                            "Min_FlowRate", "Max_FlowRate", "Avg_FlowRate", "Min_SPP", "Max_SPP", "Avg_SPP")
    'Convert Depth
    For i = 0 To 18
        If i <> 3 Then
            If Len(txtBitRunData(i)) <> 0 Then
                aConData(i) = cu.storeY("BitRunData", CStr(aBitData(i)), CDbl(IIf(Len(txtBitRunData(i).Text) = 0, 0, txtBitRunData(i).Text)))
            Else
                aConData(i) = "Null"
            End If
        ElseIf i = 3 Then
            If Len(txtBitRunData(i)) <> 0 Then
                aConData(i) = CDbl(IIf(Len(txtBitRunData(i).Text) = 0, 0, txtBitRunData(i).Text))
            Else
                aConData(i) = "Null"
            End If
        End If
    Next i
    
    If mvarBitID = "" Then


        sSql = ""
        sSql = "INSERT INTO BitRunData " & _
               " (BitRun_ID,Well_ID, Hole_ID, BitRunNo, BitSize, DateIn," & _
               " DateOut, BitName, BitMaker, BitCode, BitType, DepthIn, DepthOut," & _
               " No_Jets, Min_ROP, Max_ROP, Avg_ROP, Min_WOB, Max_WOB," & _
               " Avg_WOB, Min_Torq, Max_Torq, Avg_Torq, Min_FlowRate, Max_FlowRate," & _
               " Avg_FlowRate, Min_SPP, Max_SPP, Avg_SPP, IADC_BitGrade, Comments)" & _
               " VALUES ("
        'BitRun_ID is automatically generated GUID
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(Current.Well.HoleID) & ", "
        'LLSeqNo is automatically generated DateTime (a Timestamp of creation on server)
        sSql = sSql & SqlChar(txtBitRunText(0).Text) & ", "
        sSql = sSql & aConData(0) & ", "
        sSql = sSql & IIf(IsNull(dtpDateIn.value), "NULL", SqlChar(Format(dtpDateIn.value, "dd-MMM-yyyy h:mm AMPM"))) & ", "
        sSql = sSql & IIf(IsNull(dtpDateOut.value), "NULL", SqlChar(Format(dtpDateOut.value, "dd-MMM-yyyy h:mm AMPM"))) & ", "
        sSql = sSql & SqlChar(txtBitRunText(3).Text) & ", "
        sSql = sSql & SqlChar(txtBitRunText(1).Text) & ", "
        sSql = sSql & SqlChar(txtBitRunText(4).Text) & ", "
        sSql = sSql & SqlChar(txtBitRunText(2).Text) & ", "
        sSql = sSql & aConData(1) & ", "
        sSql = sSql & aConData(2) & ", "
        sSql = sSql & aConData(3) & ", "
        sSql = sSql & aConData(4) & ", "
        sSql = sSql & aConData(5) & ", "
        sSql = sSql & aConData(6) & ", "
        sSql = sSql & aConData(7) & ", "
        sSql = sSql & aConData(8) & ", "
        sSql = sSql & aConData(9) & ", "
        sSql = sSql & aConData(10) & ", "
        sSql = sSql & aConData(11) & ", "
        sSql = sSql & aConData(12) & ", "
        sSql = sSql & aConData(13) & ", "
        sSql = sSql & aConData(14) & ", "
        sSql = sSql & aConData(15) & ", "
        sSql = sSql & aConData(16) & ", "
        sSql = sSql & aConData(17) & ", "
        sSql = sSql & aConData(18) & ", "
        'sSQL = sSQL & aConData(19) & ", "
        sSql = sSql & SqlChar(txtBitRunText(5).Text) & ", "
        sSql = sSql & SqlChar(txtBitRunText(6).Text)
        sSql = sSql & ")"
    Else
        'We are in edit mode
    
        
        If txtBitRunText(0).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitRunNo = " & SqlChar(txtBitRunText(0).Text)
        End If
        If txtBitRunData(0).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitSize = " & aConData(0)
        End If
        If dtpDateIn.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DateIn = " & IIf(IsNull(dtpDateIn.value), "NULL", SqlChar(Format(dtpDateIn.value, "dd-MMM-yyyy h:mm AMPM")))
        End If
        If dtpDateOut.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DateOut = " & IIf(IsNull(dtpDateOut.value), "NULL", SqlChar(Format(dtpDateOut.value, "dd-MMM-yyyy h:mm AMPM")))
        End If
        If txtBitRunText(3).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitName = " & SqlChar(txtBitRunText(3).Text)
        End If
        If txtBitRunText(1).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitMaker = " & SqlChar(txtBitRunText(1).Text)
        End If
        If txtBitRunText(4).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitCode = " & SqlChar(txtBitRunText(4).Text)
        End If
        If txtBitRunText(2).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "BitType = " & SqlChar(txtBitRunText(2).Text)
        End If
        For i = 1 To 18
            If txtBitRunData(i).DataChanged Then
                If Len(sSql) > 0 Then sSql = sSql & ", "
                If i <> 3 Then
                    sSql = sSql & aBitData(i) & " = " & aConData(i)
                Else
                    sSql = sSql & aBitData(i) & " = " & IIf(Len(txtBitRunData(i).Text) = 0, "Null", txtBitRunData(i).Text)
                End If
            End If
        Next i
        If txtBitRunText(5).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "IADC_BitGrade = " & SqlChar(txtBitRunText(5).Text)
        End If
        If txtBitRunText(6).DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "Comments = " & SqlChar(txtBitRunText(6).Text)
        End If
        sSql = sSql & " WHERE BitRun_ID = " & SqlChar(mvarBitID)

        sSql = "UPDATE BitRunData SET " & sSql
    End If

    RWEB_Open
    
    cnRweb.Execute sSql

    If mvarBitID = "" Then

        'Get the Id for the newly created lesson learned if no errors
        Set rs = New ADODB.Recordset
        sSql = "SELECT BitRun_ID FROM BitRunData WHERE DateCreated = (SELECT Max(DateCreated) FROM BitRunData)"
        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        If Not rs.EOF Then
            mvarBitID = rs.fields("BitRun_ID").value
        End If
        rs.Close
    
    End If

exit_sub:
   ReleaseObject rs
   RWEB_Close
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveBitData"
    Resume exit_sub
    
    Resume Next
End Sub

Private Sub Form_Terminate()
    Set cu = Nothing

End Sub

Private Sub txtBitRunData_Change(index As Integer)
DataChanged = True
End Sub

Private Sub txtBitRunText_Change(index As Integer)
DataChanged = True
End Sub
