VERSION 5.00
Begin VB.Form frmHornerPlot 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Horner Plot"
   ClientHeight    =   8190
   ClientLeft      =   690
   ClientTop       =   720
   ClientWidth     =   11160
   Icon            =   "frmHornerPlot2X.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8190
   ScaleWidth      =   11160
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Plot Type"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1725
      Left            =   8010
      TabIndex        =   17
      Top             =   6330
      Width           =   1575
      Begin VB.OptionButton optPlotType 
         Caption         =   "Plot Data"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   1350
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Gradient"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   840
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Horner Plot"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   330
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9720
      TabIndex        =   4
      Top             =   7710
      Width           =   1215
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh"
      Height          =   375
      Left            =   9720
      TabIndex        =   3
      Top             =   6360
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Returned Data (Checked BHT and Gradient will be saved to database)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1725
      Left            =   180
      TabIndex        =   1
      Top             =   6330
      Width           =   7695
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   3
         Left            =   7260
         TabIndex        =   28
         Top             =   1350
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   2
         Left            =   7260
         TabIndex        =   27
         Top             =   1020
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   1
         Left            =   7260
         TabIndex        =   26
         Top             =   660
         Width           =   255
      End
      Begin VB.CheckBox chkBHT 
         Caption         =   "Check1"
         Height          =   255
         Index           =   0
         Left            =   7260
         TabIndex        =   25
         Top             =   330
         Value           =   1  'Checked
         Width           =   255
      End
      Begin VB.TextBox txtAverageBHT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   22
         Top             =   1320
         Width           =   945
      End
      Begin VB.TextBox txtAverageGradient 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   21
         Top             =   1320
         Width           =   945
      End
      Begin VB.TextBox txtShellGradient 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   16
         Top             =   975
         Width           =   945
      End
      Begin VB.TextBox txtHornerModGradient 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   15
         Top             =   645
         Width           =   945
      End
      Begin VB.TextBox txtHornerGradient 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6090
         TabIndex        =   14
         Top             =   300
         Width           =   945
      End
      Begin VB.TextBox txtShellBHT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   10
         Top             =   975
         Width           =   945
      End
      Begin VB.TextBox txtHornerModBHT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2550
         TabIndex        =   9
         Top             =   645
         Width           =   945
      End
      Begin VB.TextBox txtExtrapHornerBHT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2550
         TabIndex        =   8
         Top             =   300
         Width           =   945
      End
      Begin VB.Label lblAverageBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Average BHT (x)"
         Height          =   255
         Left            =   480
         TabIndex        =   24
         Top             =   1350
         Width           =   2025
      End
      Begin VB.Label lblAverageGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Average Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   23
         Top             =   1350
         Width           =   2385
      End
      Begin VB.Label lblShellGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Shell Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   13
         Top             =   1005
         Width           =   2385
      End
      Begin VB.Label lblHornerModGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Horner Mod. Gradient (x)"
         Height          =   255
         Left            =   3570
         TabIndex        =   12
         Top             =   645
         Width           =   2475
      End
      Begin VB.Label lblHornerGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Horner Gradient (x)"
         Height          =   255
         Left            =   3660
         TabIndex        =   11
         Top             =   300
         Width           =   2385
      End
      Begin VB.Label lblShellBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Shell Method BHT (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   7
         Top             =   1005
         Width           =   2415
      End
      Begin VB.Label lblHornerModBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Horner Modified BHT (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   6
         Top             =   645
         Width           =   2415
      End
      Begin VB.Label lblExtrapHornerBHT 
         Alignment       =   1  'Right Justify
         Caption         =   "Extrap. Horner BHT (x)"
         Height          =   255
         Left            =   570
         TabIndex        =   5
         Top             =   300
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Horner Plot OLE Object"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6135
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   10815
      Begin VB.OLE OLE1 
         Class           =   "Excel.Sheet.8"
         Height          =   5745
         Left            =   120
         SizeMode        =   1  'Stretch
         TabIndex        =   2
         Top             =   240
         UpdateOptions   =   2  'Manual
         Width           =   10575
      End
   End
End
Attribute VB_Name = "frmHornerPlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim xlsChart As Excel.Chart
Dim xlsWorkBook As Excel.Workbook
Attribute xlsWorkBook.VB_VarHelpID = -1
Dim xlsSheet As Excel.Worksheet
Dim xlsPicture As Excel.PictureFormat
Dim xlsOleObject As Excel.OLEObject
Dim xlsApp As Excel.Application
Dim Shape As Excel.Shape
Dim ReportName As String
Dim iVarCount As Integer
'lCurrentLoggingSuite = frmLoggingSuite.rs_Logging![Suite]
'lCurrentLoggingSuiteID = frmLoggingSuite.rs_Logging![WHAuto]
'dLoggingDate = frmLoggingSuite.rs_Logging![Date]
'lSeaBedTemp = frmLoggingSuite.rs_Logging!Sea_Bed_Temp
'lLoggersDepth = frmLoggingSuite.rs_Logging!Loggers_Depth


Dim lCurrentLoggingSuite As Long
Dim lCurrentLoggingSuiteId As String
Dim dLoggingDate As Date
Dim lSeaBedTemp As Double
Dim sSeabedTempLabel As String
Dim lLoggersDepth As Double
Dim sLoggersDepthLabel As String
Dim sHDDepthLabel As String
Dim sHDTempLabel As String
Dim sGGD_Depth_Label As String
Dim sTXLabel As String
Dim sTSCSLAbel As String
Dim sGGD_Temp_Label As String
Dim sSM_Rock_Column_LAbel As String
Dim sSM_First_Log_temp_Label As String
Dim sSM_Corr_temp_Label As String
Dim sSM_Thermal_Gradient_Label As String
Dim sEBHT_Label As String
Dim sHorner_Modified_Label As String
Dim sHD_Gradient As String
Dim sHM_Gradient As String
Dim sSM_Gradient As String
Dim ABHT_Label As String
Dim lMudSelect As String
Dim sLogoPath As String

Dim Cu As UOM
Private stbl As String
Private fld As ADODB.field
Dim fEdit() As Variant
Dim ExBHT As Variant
Dim rs_BHT As ADODB.Recordset

Dim ExBHTMethod As Variant
Dim GeoGradient As Variant
Dim rsLogos As ADODB.Recordset



Private Sub btnClose_Click()
  Unload Me
End Sub


Private Sub btnRefresh_Click()
On Error GoTo 0 'err_handler

'Dim dbTemp As DAO.Database
Dim rsTempData As ADODB.Recordset
Dim rsGas As ADODB.Recordset
Dim rsOil As ADODB.Recordset
Dim rsOutlier As ADODB.Recordset
Dim rsHydro As ADODB.Recordset
Dim rsWell As ADODB.Recordset
Dim rsMudCheck As ADODB.Recordset
Dim i As Integer
Dim sSQL As String
Dim lWaterDepth As Double, lDateDiff As Double
Dim sWaterDepthLabel As String
Dim T As Long, tx  As Double
Dim iRow As Integer, iTop As Integer, iBottom As Integer
Dim iColumn As Integer
Dim lRigRT As Double
Dim sRigRTLabel As String
Dim dDateMudCheck As Date, dLoggingDate As Date
Dim sShapeName As String

iVarCount = iVarCount + 1


'On Error GoTo err_handler
ShowStatus ("Setting up chart data...")
Screen.MousePointer = vbHourglass


sSQL = "SELECT Well_Table.Rig_RT_above_Datum, Well_Table.Water_Depth" _
        & " FROM Well_Table WHERE [Seq] = '" & WellID & "'"
'Set dbTemp = Workspaces(0).OpenDatabase(sdbpathname)
'Set rsWell = dbTemp.OpenRecordset(sSQL, dbOpenForwardOnly)

Set rsWell = New ADODB.Recordset
rsWell.CursorLocation = adUseClient
If cnRweb.State <> adStateOpen Then
    cnRweb.Open
End If
rsWell.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsWell.ActiveConnection = Nothing
If cnRweb.State <> adStateClosed Then
    cnRweb.Close
End If

lRigRT = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
   Cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell!Rig_RT_Above_datum))
sRigRTLabel = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
   "RT Elevation (" & Cu.Label("well_Table", "Rig_RT_above_Datum")) & "):" '.Label("Well_Table", "Rig_RT_above_Datum")
  
lWaterDepth = IIf(IsNull(rsWell!Water_Depth), Empty, _
   Cu.getX("Well_Table", "Water_Depth", rsWell!Water_Depth))
sWaterDepthLabel = IIf(IsNull(rsWell!Water_Depth), Empty, _
   "Water Depth (" & Cu.Label("Well_Table", "Water_Depth")) & "):"
  
rsWell.Close
Set rsWell = Nothing


sSQL = "SELECT Wireline_Mud_Table.WHAuto, Wireline_Mud_Table.[WMAuto]" _
        & " From Wireline_Mud_Table" _
        & " WHERE (((Wireline_Mud_Table.WHAuto)= '" & lCurrentLoggingSuiteId & "'))"
        

Set rsTempData = New ADODB.Recordset
If cnRweb.State <> adStateOpen Then
    cnRweb.Open
End If
rsTempData.CursorLocation = adUseClient
rsTempData.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsTempData.ActiveConnection = Nothing
If cnRweb.State <> adStateClosed Then
    cnRweb.Close
End If
Select Case rsTempData.RecordCount
  Case 0
     MsgBox ("No Data to Plot!")
     rsTempData.Close
     Set rsTempData = Nothing
     GoTo exit_sub
  Case Is > 1
 '  MsgBox ("More than 1 set of data exists")
    Load frmMudSelect
  ' frmMudSelect.Initialise
    If frmLoggingSuite.Retval = OK Then
        ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        frmMudSelect.Show vbModal
        If frmLoggingSuite.Retval = OK Then
           'Get the Mud AutoNumber
            lMudSelect = frmMudSelect.lMudSelect
            Unload frmMudSelect
            rsTempData.Close
        Else
            ShowStatus "Ready..."
            Screen.MousePointer = vbDefault
            lMudSelect = ""
           'MsgBox "No data returned.", vbOKOnly + vbInformation
            Unload frmMudSelect
            rsTempData.Close
            Set rsTempData = Nothing
            GoTo exit_sub
        End If
    Else
       'ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        MsgBox "No Logging Suites exist for this well", vbOKOnly + vbInformation, "No Logging Suites"
        Unload frmMudSelect
        rsTempData.Close
        Set rsTempData = Nothing
        GoTo exit_sub
    End If
    
  Case Is = 1
    lMudSelect = rsTempData.Fields("WMAuto").Value
    rsTempData.Close

End Select

  
  sSQL = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
    & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
    & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
    & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
    & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
    & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
    & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod" _
    & " FROM Wireline_Header_Table INNER JOIN Wireline_Mud_Table INNER JOIN " _
    & " Wireline_Run_Table ON Wireline_Mud_Table.WMAuto = " _
    & " Wireline_Run_Table.WMAuto ON Wireline_Header_Table.WHAuto = " _
    & " Wireline_Run_Table.WHAuto AND Wireline_Header_Table.WHAuto = " _
    & " Wireline_Mud_Table.WHAuto" _
    & " WHERE Wireline_Run_Table.WHAuto= '" & lCurrentLoggingSuiteId & "'" _
    & " AND Wireline_Mud_Table.WMAuto = '" & lMudSelect & "'" _
    & " AND Wireline_Run_Table.Useforhorner = 1" & "" _
    & " ORDER BY Wireline_Run_Table.Run_Number"

  If cnRweb.State <> adStateOpen Then
    cnRweb.Open
  End If
  Set rs_BHT = New ADODB.Recordset
  rs_BHT.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_BHT.ActiveConnection = Nothing
  If cnRweb.State <> adStateClosed Then
    cnRweb.Close
  End If
  
  If rs_BHT.RecordCount > 0 Then
    Select Case rs_BHT!ExBHTMethod
      Case "Horner Method"
        chkBHT(0) = 1
      Case "Horner Modified Method"
        chkBHT(1) = 1
      Case "Shell Method"
        chkBHT(2) = 1
      Case "Averaged Method"
        chkBHT(3) = 1
    End Select
  End If

Load frmGraph
Set frmGraph.GraphSystem = Nothing
Set frmGraph.GraphSystem = New CGraphSystem

frmGraph.GraphSystem.ChartBackColor = &HCAFFFF 'Yellow

ShowStatus ("Setting up Excel spreadsheet to receive data...")
'sLoggersDepthLabel = CStr(cu.Label("wireline_Header_Tabel", "Loggers_Depth"))

OLE1.UpdateOptions = 2
'
'check if excel is open..
'Dim sHD_Gradient As String
'Dim sHM_Gradient As String
'Dim sSM_Gradient As String
sHDDepthLabel = "Depth" & vbLf & "(" & Cu.Label("WireLine_Run_Table", "MaxBHTDepth") & " MDRT)"
sHDTempLabel = "Temp" & vbLf & "(" & Cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sGGD_Depth_Label = "Depth" & vbLf & "(" & Cu.Label("WireLine_Run_Table", "MaxBHTDepth") & ")"
sGGD_Temp_Label = "Temp." & vbLf & "(" & Cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Rock_Column_LAbel = "Rock Column (" & Cu.Label("WireLine_Run_Table", "MaxBHTDepth") & ")"
sSM_First_Log_temp_Label = "First Log Temp (" & Cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Corr_temp_Label = "Shell Corrected Temp. (" & Cu.Label("WireLine_Run_Table", "Max_BHT") & ")"
sSM_Thermal_Gradient_Label = "Geothermal Gradient (" & Cu.Label("WireLine_Header_Table", "GeoGradient") & ")"
sEBHT_Label = "Extrap. BHT " & Cu.Label("WireLine_Header_Table", "ExBHT")
sHorner_Modified_Label = "Horner Modified " & Cu.Label("WireLine_Header_Table", "ExBHT")
ABHT_Label = "Average BHT " & Cu.Label("WireLine_Header_Table", "ExBHT")
sHD_Gradient = Cu.Label("WireLine_Header_Table", "GeoGradient")
sHM_Gradient = Cu.Label("WireLine_Header_Table", "GeoGradient")
sSM_Gradient = Cu.Label("WireLine_Header_Table", "GeoGradient")

'xfrmGraph.GraphSystem.YAxisLabel.Caption = sHDDepthLabel
'xfrmGraph.GraphSystem.YAxisLabel.Visible = True
'
'xfrmGraph.GraphSystem.XAxisLabel.Caption = sHDTempLabel

Set xlsWorkBook = GetObject(sDBPath & "horner.xls")
xlsWorkBook.Activate
With xlsWorkBook.Sheets("horner_Data")
    .Activate
    'Before Filling Cells with data, Clear the named ranges
    .Range("Depth").ClearContents
    .Range("Deg_C").ClearContents
    .Range("t").ClearContents
    .Range("Date").ClearContents
    .Range("Suite").ClearContents
    .Range("SBAT").ClearContents
    .Range("Water_Depth").ClearContents
    .Range("RTE").ClearContents
    .Range("Log_Depth").ClearContents
    .Range("t__tx_t").ClearContents
    .Range("CircTime").ClearContents
    '.Range("First_Log_Temp").ClearContents
End With
With xlsWorkBook.Sheets("horner_data")
    'Dim sSM_Rock_Column_LAbel As String
    'Dim sSM_First_Log_temp_Label As String
    'Dim sSM_Corr_temp_Label As String
    'Dim sSM_Thermal_Gradient_Label As String
    'Dim sEBHT_Label As String
    'Dim sHorner_Modified_Label As String
    'Dim ABHT_Label As String
    .Activate
    .Range("Well").Value = Trim(sWellName)
    .Range("DAte").Value = dLoggingDate
    .Range("Suite").Value = lCurrentLoggingSuite
    .Range("SBAT").Value = lSeaBedTemp
    .Range("Water_depth").Value = lWaterDepth
    .Range("RTE").Value = lRigRT
    .Range("RT_Elevation_Label").Value = sRigRTLabel
    .Range("Log_Depth").Value = lLoggersDepth
    .Range("Log_Depth_Label").Value = sLoggersDepthLabel
    .Range("Sea_Bed_Temp_Label").Value = sSeabedTempLabel
    .Range("Water_depth_Label").Value = sWaterDepthLabel
    .Range("Horner_Data_Depth_Label").Value = sHDDepthLabel
    .Range("Horner_Data_Temp_Label").Value = sHDTempLabel
    .Range("GDD_HD_Depth_Label").Value = sGGD_Depth_Label
    .Range("GGD_HD_Temp_Label").Value = sGGD_Temp_Label
    .Range("GGD_HM_Depth_Label").Value = sGGD_Depth_Label
    .Range("GGD_HM_Temp_Label").Value = sGGD_Temp_Label
    .Range("GGD_SM_Depth_Label").Value = sGGD_Depth_Label
    .Range("GGD_SM_Temp_Label").Value = sGGD_Temp_Label
    .Range("SM_RockColumn_Label").Value = sSM_Rock_Column_LAbel
    .Range("SM_First_Log_Temp_Label").Value = sSM_First_Log_temp_Label
    .Range("SM_Corr_Temp_Label").Value = sSM_Corr_temp_Label
    .Range("SM_Thermal_Gradient_Label").Value = sSM_Thermal_Gradient_Label
    .Range("EBHT_Label").Value = sEBHT_Label
    .Range("Horner_Modified_Label").Value = sHorner_Modified_Label
    .Range("ABHT_Label").Value = ABHT_Label
    .Range("HD_Gradient_Label").Value = sHD_Gradient
    .Range("HM_Gradient_Label").Value = sHM_Gradient
    .Range("SM_Gradient").Value = sSM_Gradient
End With
'Set the cursor to the first cell
iRow = 9
iColumn = 2

Dim sXArr() As Single
Dim sYArr() As Single
Dim nArr As Long
Dim oSeries As CSeries
Dim sBHTShell As Single
Dim sBHTHorner As Single
Dim sSlope As Single

ReDim sXArr(0)
ReDim sYArr(0)
nArr = 0

ShowStatus ("Populating Excel spreadsheet with data...")
With xlsWorkBook.Sheets("Horner_Data")
.Activate
   
   If optPlotType(1).Value <> True Then
      Set oSeries = frmGraph.GraphSystem.Series.Add("Horner Plot", "Horner Plot")
      oSeries.ShowDataLabel = True
      oSeries.DataLabelContents = dlyValue
      oSeries.SeriesShape = stCircle
      oSeries.SeriesShapeColor = vbRed
      oSeries.ShowTrendline = True
      oSeries.TrendlineColor = &HC00000 'vbBlue
      oSeries.TrendlineSize = 2
   End If
   
Do While Not rs_BHT.EOF
    tx = IIf(IsNull(rs_BHT.Fields("Circ_Time").Value), 0, _
      Cu.getX("Wireline_Mud_Table", "Circ_Time", rs_BHT.Fields("Circ_Time").Value))
    sTXLabel = Cu.Label("Wireline_Mud_Table", "Circ_Time")
    'sTSCSLAbel = cu.Label("Wireline_Run_Table", "Date_Time_Circ_Stopped")
    lDateDiff = 0
    If Not IsNull(rs_BHT.Fields("Date_Time_Circ_Stopped").Value) _
      And Not IsNull(rs_BHT.Fields("Date_Time_On_Bottom").Value) _
    Then
      lDateDiff = (DateDiff("s", rs_BHT.Fields("Date_Time_Circ_Stopped").Value, _
        rs_BHT.Fields("Date_Time_On_Bottom").Value)) / 3600
    End If
    
   nArr = nArr + 1
   ReDim Preserve sXArr(nArr - 1)
   ReDim Preserve sYArr(nArr - 1)
   
    .Cells(iRow, iColumn).Value = IIf(IsNull(rs_BHT.Fields("MaxBHTDepth").Value), 0, _
      Cu.getX("Wireline_Run_Table", "MaxBHTDepth", rs_BHT.Fields("MaxBHTDepth").Value))
      
    .Cells(iRow, iColumn + 1).Value = IIf(IsNull(rs_BHT.Fields("Max_BHT").Value), 0, _
      Cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.Fields("Max_BHT").Value))
      
    sYArr(nArr - 1) = IIf(IsNull(rs_BHT.Fields("Max_BHT").Value), 0, Cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.Fields("Max_BHT").Value))
    
    .Cells(iRow, iColumn + 2).Value = lDateDiff
    .Cells(iRow, iColumn + 3).Value = tx
    If tx > 0 And lDateDiff > 0 Then
      .Cells(iRow, iColumn + 4).Value = lDateDiff / (tx + lDateDiff)
      If optPlotType(1).Value <> True Then
         sXArr(nArr - 1) = lDateDiff / (tx + lDateDiff)
      Else
         sXArr(nArr - 1) = Log(lDateDiff / (tx + lDateDiff))
      End If
    End If
    
    If optPlotType(1).Value <> True Then
         oSeries.SeriesPoints.Add sXArr(nArr - 1), sYArr(nArr - 1)
    End If
    
    iRow = iRow + 1
    rs_BHT.MoveNext
Loop
    xlsWorkBook.RefreshAll
End With

ShowStatus ("Retrieving data...")
   
   If optPlotType(1).Value = True Then
      sBHTHorner = Intercept(sYArr(), sXArr(), sSlope)
      sBHTShell = ShellCorrectedTemp(sYArr(0))
   
      Set oSeries = frmGraph.GraphSystem.Series.Add("Horner", "Horner")
      With oSeries
         .ShowDataLabel = True
         .DataLabelContents = dlXValue
         .SeriesShape = stDiamond
         .SeriesShapeColor = &HC00000 'Blue
         .ShowTrendline = True
         .TrendlineColor = vbBlack
         .TrendlineSize = 2
         .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
         .SeriesPoints.Add CSng(sBHTHorner), CSng(lLoggersDepth - lRigRT)
      End With
      
      Set oSeries = frmGraph.GraphSystem.Series.Add("Shell Method", "Shell Method")
      With oSeries
         .ShowDataLabel = True
         .DataLabelContents = dlXValue
         .SeriesShape = stCross
         .SeriesShapeColor = &H8000& 'Green
         .ShowTrendline = True
         .TrendlineColor = &H8000&  'vbGreen
         .TrendlineSize = 2
         .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
         .SeriesPoints.Add CSng(sBHTShell), CSng(lLoggersDepth - lRigRT)
      End With
      
      Set oSeries = frmGraph.GraphSystem.Series.Add("Horner Modified", "Horner Modified")
      With oSeries
         .ShowDataLabel = True
         .DataLabelContents = dlXValue
         .SeriesShape = stTriangle
         .SeriesShapeColor = vbRed '&HC0& 'Red
         .ShowTrendline = True
         .TrendlineColor = &HC00000 'vbBlue
         .TrendlineSize = 2
         .SeriesPoints.Add CSng(lSeaBedTemp), CSng(lWaterDepth)
         .SeriesPoints.Add CSng(sBHTHorner * 1.09), CSng(lLoggersDepth - lRigRT)
      End With
   End If
   
With xlsWorkBook.Sheets("horner_Data")
    If IsNumeric(.Range("BHT_Horner")) Then _
      txtExtrapHornerBHT.Text = Format(Str$(.Range("BHT_Horner").Value), "#####.##")
    If IsNumeric(.Range("BHT_Modified")) Then _
      txtHornerModBHT.Text = Format(Str$(.Range("BHT_Modified").Value), "#####.##")
      
    If IsNumeric(.Range("Shell_corr_Temp")) Then _
      txtShellBHT.Text = Format(Str$(.Range("Shell_corr_Temp").Value), "#####.##")
      
    If IsNumeric(.Range("AverageBHT")) Then _
      txtAverageBHT.Text = Format(Str$(.Range("AverageBHT").Value), "#####.##")
     
    If IsNumeric(.Range("Horner_Gradient")) Then _
      txtHornerGradient.Text = Format(Str$(.Range("Horner_Gradient").Value), "#####.##")
   
    If IsNumeric(.Range("Horner_Mod_Gradient")) Then _
      txtHornerModGradient.Text = Format(Str$(.Range("Horner_Mod_Gradient").Value), "#####.##")
    
    If IsNumeric(.Range("Shell_Gradient")) Then _
      txtShellGradient.Text = Format(Str$(.Range("Shell_Gradient").Value), "#####.##")
      
    If IsNumeric(.Range("AverageGradient")) Then _
      txtAverageGradient.Text = Format(Str$(.Range("AverageGradient").Value), "#####.##")
    
End With



Load_Logos
Call BlobToFile(rsLogos!logoObject, sLogoPath)

Dim objSheet As Excel.Worksheet
Dim objObject As Excel.OLEObject
Dim objWorkBook As Excel.Workbook
Dim objShape As Excel.Shape
Dim txtText As String
Dim txtText1 As String
Dim Left As Integer, Top As Integer, Width As Integer, Height As Integer
xlsWorkBook.Sheets("horner_plot").Activate
OLE1.SourceDoc = sDBPath & "Horner.xls"
OLE1.CreateLink sDBPath & "Horner.xls"
OLE1.Update
OLE1.Refresh

rs_BHT.MoveFirst
Dim sASFTLAbel As String
Dim sLgrDepthLabel As String
Dim sRTELabel As String
Dim sWDLabel As String
sASFTLAbel = " (" & Cu.Label("Wireline_Header_Table", "Sea_Bed_Temp") & ")"
sLgrDepthLabel = " (" & Cu.Label("Wireline_Header_Table", "Loggers_Depth") & " MDRT)"
sRTELabel = " (" & Cu.Label("Well_Table", "Rig_RT_Above_Datum") & ")"
sWDLabel = " (" & Cu.Label("Well_Table", "Water_Depth") & ")"
txtText = ""
txtText1 = ""
txtText = "Horner Temperature Plot" & vbLf _
            & sWellName & vbLf _
            & "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf _
            & "Tx = " & tx & " " & sTXLabel & vbLf _
            & "t = Time Since Circ Stopped (Hrs)" & vbLf _
            & "Extrapolated BHT  = " & Format(Val(txtExtrapHornerBHT), "0.00") & sASFTLAbel & vbLf _
            & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf _
            & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf _
            & "Rig RTE = " & Format(lRigRT, "#.0") & sRTELabel & "," & " WD = " & Format(lWaterDepth, "#.##") & sWDLabel & vbLf
            '& "Author: (Enter Author Name)" & vbLf
txtText1 = "Geothermal Gradient Plot" & vbLf _
            & sWellName & vbLf _
            & "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf _
            & "Tx = " & tx & sTXLabel & vbLf _
            & "t = Time Since Circ Stopped (Hrs)" & vbLf _
            & "Geothermal Gradient  = " & Format(Val(txtHornerGradient), "0.00") & sHD_Gradient & vbLf _
            & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf _
            & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf _
            & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel & "," & " WD =" & Format(lWaterDepth, "#.##") & sWDLabel & vbLf _
            '& "Author: (Enter Author Name)" & vbLf
Set xlsChart = xlsWorkBook.Sheets("horner_plot")
'Set objSheet = xlsWorkBook.Sheets("Sheet3")
Left = rsLogos.Fields("LogoObject2Left")
Top = rsLogos.Fields("LogoObject2Top")
Width = rsLogos.Fields("LogoWidth") * (rsLogos.Fields("LogoObject2_X_Aspect_Ratio") / 100)
Height = rsLogos.Fields("LogoHeight") * (rsLogos.Fields("LogoObject2_Y_Aspect_Ratio") / 100)
On Error GoTo err_handler
With xlsChart
    .Activate
    .Visible = True
    .HasTitle = True
    '.Axes(xlCategory).AxisTitle.Caption = "Pressure (" & cu.Label(stbl, "FSIP_psia") & "a)"
    On Error Resume Next
    .Axes(xlValue).AxisTitle.Caption = "Temperature (" & Cu.Label("Wireline_Run_Table", "Max_BHT") & ")"
On Error GoTo err_handler

    .ChartTitle.Text = Trim(sWellName) & " -  WIRELINE HORNER PLOT"
    
    If optPlotType(1).Value <> True Then
      frmGraph.GraphSystem.ChartLabel.Caption = Trim(sWellName) & " -  WIRELINE HORNER PLOT"
      frmGraph.GraphSystem.ChartLabel.Font.FontName = "Arial"
      frmGraph.GraphSystem.ChartLabel.Font.Size = 12
      frmGraph.GraphSystem.ChartLabel.Font.Bold = True
      frmGraph.GraphSystem.ChartLabel.Font.Italic = False
      
      frmGraph.GraphSystem.YAxisLabel.Caption = "Temperature (" & Cu.Label("Wireline_Run_Table", "Max_BHT") & ")"
      frmGraph.GraphSystem.YAxisLabel.Font.FontName = "Arial"
      frmGraph.GraphSystem.YAxisLabel.Font.Size = 10
      frmGraph.GraphSystem.YAxisLabel.Font.Bold = True
      frmGraph.GraphSystem.YAxisLabel.Font.Italic = False
      
      frmGraph.GraphSystem.XAxisLabel.Caption = "t/(tx+t)"
      frmGraph.GraphSystem.XAxisLabel.Font.FontName = "Arial"
      frmGraph.GraphSystem.XAxisLabel.Font.Size = 10
      frmGraph.GraphSystem.XAxisLabel.Font.Bold = True
      frmGraph.GraphSystem.XAxisLabel.Font.Italic = False

      frmGraph.GraphSystem.XAxis.LogScale = True
      
    End If
    
    OLE1.DoVerb (0)
    .Select
    If iVarCount = 1 Then
    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
    For Each Shape In xlsChart.Shapes
        If Shape.Type = msoPicture Then
            sShapeName = Shape.Name
            .Shapes(sShapeName).Line.Style = msoLineSingle
            .Shapes(sShapeName).Line.Visible = msoTrue
            .Shapes(sShapeName).Fill.BackColor.RGB = RGB(0, 0, 0)
        End If
    Next
    End If
    OLE1.Update
    .Application.WindowState = xlMinimized
    '.Shapes("AutoShape 3").TextFrame.Characters.Text = "" 'txtText
    .Shapes("AutoShape 3").TextFrame.Characters.Text = txtText
End With
    xlsWorkBook.RefreshAll
    'SendKeys "{F9}"
Set xlsChart = Nothing
Set xlsChart = xlsWorkBook.Sheets("gradient")
With xlsChart
    .Activate
    .Visible = True
    .HasTitle = True
    .Axes(xlCategory).AxisTitle.Caption = "Temperature  (" & Cu.Label("Wireline_run_Table", "Max_BHT") & ")"
    .Axes(xlValue).AxisTitle.Caption = "Depth (" & Cu.Label("Wireline_Run_Table", "MaxBHTDepth") & " MDRT)"
    .ChartTitle.Text = Trim(sWellName) & "   GEOTHERMAL GRADIENT PLOT"
    
   If optPlotType(1).Value = True Then
      With frmGraph.GraphSystem.ChartLabel
         .Caption = Trim(sWellName) & "   GEOTHERMAL GRADIENT PLOT"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 12
         End With
      End With
      With frmGraph.GraphSystem.XAxisLabel
         .Caption = "Temperature  (" & Cu.Label("Wireline_run_Table", "Max_BHT") & ")"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 10
         End With
      End With
   
      With frmGraph.GraphSystem.YAxisLabel
         .Caption = "Depth (" & Cu.Label("Wireline_Run_Table", "MaxBHTDepth") & " MDRT)"
         With .Font
            .Bold = True
            .FontName = "Arial"
            .Size = 10
         End With
      End With
   End If

Dim sMaxX As Single, sMaxY As Single
Dim oPoint As CSeriesPoint
Dim lMultFactor As Single

   sMaxX = 0: sMaxY = 0
   For Each oSeries In frmGraph.GraphSystem.Series
      For Each oPoint In oSeries.SeriesPoints
         If oPoint.X > sMaxX Then
            sMaxX = oPoint.X
         End If
         If oPoint.Y > sMaxY Then
            sMaxY = oPoint.Y
         End If
      Next
   Next
   
   'Auto scale the Axis
   'sMaxX = ((sMaxX \ 20) + 2) * 20
   
   If Not frmGraph.GraphSystem.XAxis.LogScale Then
      sMaxX = sMaxX / 8   '7 Divisions
      lMultFactor = 8
      If sMaxX > 10 Then
         sMaxX = sMaxX / 10
         lMultFactor = lMultFactor * 10
         If sMaxX > 10 Then
            sMaxX = sMaxX / 10
            lMultFactor = lMultFactor * 10
         End If
      End If
      sMaxX = Round(sMaxX + 0.5) * lMultFactor
      
      frmGraph.GraphSystem.XAxis.Max = sMaxX
      frmGraph.GraphSystem.XAxis.Unit = sMaxX \ 8 '20
   Else
      frmGraph.GraphSystem.XAxis.Min = 0 '.1
      frmGraph.GraphSystem.XAxis.Max = 1
      frmGraph.GraphSystem.XAxis.Unit = 0.1
      frmGraph.GraphSystem.XAxis.Decimals = 1
   End If
   
   'sMaxY = ((sMaxY \ 200) + 2) * 200
   sMaxY = sMaxY / 10   '10 Divisions
   lMultFactor = 10
   If sMaxY > 15 Then
      sMaxY = sMaxY / 10
      lMultFactor = lMultFactor * 10
      If sMaxY > 10 Then
         sMaxY = sMaxY / 10
         lMultFactor = lMultFactor * 10
      End If
   Else
      If sMaxY > 10 Then
         lMultFactor = lMultFactor * 1.1   'Up it by 10%
      End If
   End If
   sMaxY = Round(sMaxY + 0.5) * lMultFactor
   
'   frmGraph.GraphSystem.YAxis.Min = 100
   'frmGraph.GraphSystem.YAxis.Max = sMaxY
   frmGraph.GraphSystem.YAxis.Unit = (sMaxY - frmGraph.GraphSystem.YAxis.Min) \ 10 '200
   frmGraph.GraphSystem.YAxis.Max = frmGraph.GraphSystem.YAxis.Min + (((sMaxY - frmGraph.GraphSystem.YAxis.Min) \ 10) * 10)
   
   If optPlotType(1).Value = True Then
      frmGraph.GraphSystem.YAxis.Reverse = True
   Else
      frmGraph.GraphSystem.YAxis.Reverse = False
   End If
   
    'OLE1.DoVerb (0)
    .Select
    If iVarCount = 1 Then
    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left + 25, Top, Width, Height
    For Each Shape In xlsChart.Shapes
        If Shape.Type = msoPicture Then
            sShapeName = Shape.Name
            .Shapes(sShapeName).Line.Style = msoLineSingle
            .Shapes(sShapeName).Line.Visible = msoTrue
        End If
    Next
    End If
    OLE1.Update
    .Application.WindowState = xlMinimized
    '.Shapes("AutoShape 1").TextFrame.Characters.Text = "" 'txtText1
    .Shapes("AutoShape 1").TextFrame.Characters.Text = txtText1
    
   With frmGraph.GraphSystem.GraphText
      If optPlotType(1).Value = True Then
         .Visible = True
         .HAlign = hAlignRight
         .VAlign = vAlignTop
         
         .BorderColor = &H808080 'DarkGrey
         
         'If VBA.Left$(txtText1, 1) <> vbCr Or VBA.Left$(txtText1, 1) <> vbLf Then
         '   .Text = vbCr & txtText1
         'Else
         '   .Text = txtText1
         'End If
         
         .Title = sWellName
         .SubTitle = "Geothermal Gradient Plot"
         .Text = "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf
         .Text = .Text & "Tx = " & tx & sTXLabel & vbLf
         .Text = .Text & "t = Time Since Circ Stopped (Hrs)" & vbLf
         .Text = .Text & "Geothermal Gradient  = " & Format(Val(txtHornerGradient), "0.00") & sHD_Gradient & vbLf
         .Text = .Text & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf
         .Text = .Text & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf
         .Text = .Text & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel & "," & " WD =" & Format(lWaterDepth, "#.##") & sWDLabel '& vbLf
         
         .TitleFont.Bold = True
         .TitleFont.Italic = False
         .TitleFont.FontName = "Arial"
         .TitleFont.Size = 12
         
         .SubTitleFont.Bold = True
         .SubTitleFont.Italic = False
         .SubTitleFont.FontName = "Arial"
         .SubTitleFont.Size = 10
         
         With .TextFont
            .Bold = False
            .Italic = False
            .FontName = "Arial"
            .Size = 9
         End With
      Else
         .Visible = True
         .HAlign = Left
         .VAlign = Top
         
         .BorderColor = &H808080 'DarkGrey
         
         'If VBA.Left$(txtText, 1) <> vbCr Or VBA.Left$(txtText, 1) <> vbLf Then
         '   .Text = vbCr & txtText
         'Else
         '   .Text = txtText
         'End If
         
         .Title = sWellName
         .SubTitle = "Horner Temperature Plot"
         .Text = "Wireline Logging Suite " & lCurrentLoggingSuite & vbLf
         .Text = .Text & "Tx = " & tx & sTXLabel & vbLf
         .Text = .Text & "t = Time Since Circ Stopped (Hrs)" & vbLf
         .Text = .Text & "Extrapolated BHT  = " & Format(Val(txtExtrapHornerBHT), "0.00") & sASFTLAbel & vbLf
         .Text = .Text & "Ambient Sea Floor Temp = " & Format(lSeaBedTemp, "#.0#") & sASFTLAbel & vbLf
         .Text = .Text & "Total Depth = " & Format(lLoggersDepth, "#0.0") & sLgrDepthLabel & vbLf
         .Text = .Text & "Rig RTE = " & Format(lRigRT, "0.0") & sRTELabel & "," & " WD =" & Format(lWaterDepth, "#.##") & sWDLabel '& vbLf
         
         .TitleFont.Bold = True
         .TitleFont.Italic = False
         .TitleFont.FontName = "Arial"
         .TitleFont.Size = 12
         
         .SubTitleFont.Bold = True
         .SubTitleFont.Italic = False
         .SubTitleFont.FontName = "Arial"
         .SubTitleFont.Size = 10
         
         With .TextFont
            .Bold = False
            .Italic = False
            .FontName = "Arial"
            .Size = 9
         End With
      End If
   End With
    
   With frmGraph.GraphSystem.GraphLegend
      If optPlotType(1).Value = True Then
         .Visible = True
         .HAlign = hAlignLeft
         .VAlign = vAlignBottom
         
         .BorderColor = &H808080 'DarkGrey
         
         With .Font
            .Bold = False
            .Italic = False
            .FontName = "Arial"
            .Size = 9
         End With
      Else
         .Visible = False
      End If
   End With
    
End With
OLE1.Update
OLE1.Refresh
optPlotType(2).Value = True
optPlotType(0).Value = True
DoUpdate

Set rsTempData = Nothing
ShowStatus ("Ready")
Screen.MousePointer = vbDefault


frmGraph.Show vbModal, Me

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnRefresh_Click"
  Resume exit_sub

End Sub


Private Sub DoUpdate()
Dim i As Integer

On Error GoTo err_handler

' Store extrapolated BHT and Gradient
  For i = 0 To 3
    If chkBHT(i) = 1 Then
      Select Case i
        Case 0
          ExBHTMethod = "Horner Method"
          ExBHT = IIf(Len(Trim(txtExtrapHornerBHT.Text)) > 0, _
            txtExtrapHornerBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtHornerGradient.Text)) > 0, _
            txtHornerGradient.Text, Null)
        Case 1
          ExBHTMethod = "Horner Modified Method"
          ExBHT = IIf(Len(Trim(txtHornerModBHT.Text)) > 0, _
            txtHornerModBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtHornerModGradient.Text)) > 0, _
            txtHornerModGradient.Text, Null)
        Case 2
          ExBHTMethod = "Shell Method"
          ExBHT = IIf(Len(Trim(txtShellBHT.Text)) > 0, _
            txtShellBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtShellGradient.Text)) > 0, _
            txtShellGradient.Text, Null)
        Case 3
          ExBHTMethod = "Averaged Method"
          ExBHT = IIf(Len(Trim(txtAverageBHT.Text)) > 0, _
            txtAverageBHT.Text, Null)
          GeoGradient = IIf(Len(Trim(txtAverageGradient.Text)) > 0, _
            txtAverageGradient.Text, Null)
      End Select
    End If
  Next
  
  
      
  rs_BHT!ExBHTMethod = ExBHTMethod
  stbl = "Wireline_Header_Table"
  rs_BHT!GeoGradient = Cu.storeY(stbl, "GeoGradient", GeoGradient)
  rs_BHT!ExBHT = Cu.storeY(stbl, "exBHT", ExBHT)
  rs_BHT.Update
  cnRweb.Open
  Set rs_BHT.ActiveConnection = cnRweb
  rs_BHT.UpdateBatch
  Set rs_BHT.ActiveConnection = Nothing
  cnRweb.Close
  

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoUpdate"
  Resume exit_sub
  
End Sub

Private Sub chkBHT_Click(Index As Integer)
Dim i As Integer


 
For i = 0 To 3
  If i <> Index Then
    If chkBHT(i) = 1 And chkBHT(Index) = 1 Then chkBHT(i) = 0
  End If
Next
  
If Me.Visible Then DoUpdate


End Sub





Private Sub Form_Load()
Dim i As Integer
Dim lbl As String
Dim sCap As String


On Error GoTo err_handler
  iVarCount = 0
  ShowStatus ("Loading Excel Objects...")
  Screen.MousePointer = vbHourglass
  
' set UOM labels on form
  Set Cu = frmLoggingSuite.Cu  'units of measure conversion object
  stbl = "Wireline_Header_Table"
  
  
  fEdit = Array("ExtrapHornerBHT", "HornerModBHT", "ShellBHT", "AverageBHT", _
    "HornerGradient", "HornerModGradient", "ShellGradient", "AverageGradient")
  
  For i = LBound(fEdit) To UBound(fEdit)
    lbl = "lbl" & fEdit(i)
    sCap = Me.Controls(lbl).Caption
    If i < 4 Then
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & Cu.Label(stbl, "Max_BHT_Temp") & Mid(sCap, InStr(sCap, "(x") + 2)
    Else
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & Cu.Label(stbl, "GeoGradient") & Mid(sCap, InStr(sCap, "(x") + 2)
    End If
  Next

  
  lCurrentLoggingSuite = frmLoggingSuite.lCurrentLoggingSuite
  lCurrentLoggingSuiteId = frmLoggingSuite.lCurrentLoggingSuiteId
  dLoggingDate = frmLoggingSuite.dLoggingDate
  lSeaBedTemp = Format(frmLoggingSuite.lSeaBedTemp, "0.00")
  sSeabedTempLabel = "Sea Bed Temp (" & Cu.Label("Wireline_Header_Table", "Sea_Bed_Temp") & "):"
  lLoggersDepth = frmLoggingSuite.lLoggersDepth
  sLoggersDepthLabel = "Loggers Depth (" & Cu.Label("Wireline_Header_Table", "Loggers_Depth") & "):"



'Set xlsWorkBook = GetObject(sDBPath & "horner.xls")
'Set xlsChart = xlsWorkBook.Charts("horner_plot")
'ShowStatus ("Updating OLE links...")
'OLE1.SourceDoc = sDBPath & "Horner.xls"
'OLE1.CreateLink sDBPath & "Horner.xls"
'xlsWorkBook.Sheets("horner_plot").Activate


btnRefresh_Click



exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume Next 'exit_sub

End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
  
  xlsWorkBook.[Close] False
  Set xlsChart = Nothing
  Set xlsWorkBook = Nothing
  'Set rsTempData = Nothing
  
  rs_BHT.Close
  Set rs_BHT = Nothing

End Sub


Private Sub optPlotType_Click(Index As Integer)
On Error GoTo err_handler

If Index = 0 Then
    xlsWorkBook.Sheets("horner_plot").Activate
    OLE1.SizeMode = 1
    OLE1.Update
ElseIf Index = 1 Then
    xlsWorkBook.Sheets("gradient").Activate
    OLE1.SizeMode = 1
    OLE1.Update
ElseIf Index = 2 Then
    xlsWorkBook.Sheets("horner_data").Select
    xlsWorkBook.Sheets("horner_data").Activate
    OLE1.SizeMode = 3
    OLE1.Update
End If
 

exit_sub:
  ShowStatus ("")
  Screen.MousePointer = vbDefault
  Exit Sub
  
err_handler:
If Err.Number = 462 Then
    btnRefresh_Click
    Resume Next
    'MsgBox "The sheet you are trying to access is no longer available.", vbCritical + vbOKOnly, "R-WEB Error"
Else
  LogError Err.Number, Err.Description, Me.Name & ".optPlotType_Click"
  Resume exit_sub
End If




End Sub


Private Sub Load_Logos()
Dim sSQL As String
    ReportName = "Horner.xls"
    sSQL = "SELECT LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
        & "   LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
        & "   LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
        & " FROM Logos JOIN LU_Reports ON Logos.LogoID = LU_Reports.LogoID " _
        & " AND ReportName = " & SqlChar(ReportName)
    Set rsLogos = New ADODB.Recordset
    rsLogos.CursorLocation = adUseClient
   
    If cnRweb.State <> adStateOpen Then
        cnRweb.Open
    End If
    rsLogos.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rsLogos.ActiveConnection = Nothing
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If

End Sub
