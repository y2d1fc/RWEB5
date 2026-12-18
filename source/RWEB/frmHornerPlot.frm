VERSION 5.00
Begin VB.Form frmHornerPlot 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Horner Plot"
   ClientHeight    =   7995
   ClientLeft      =   690
   ClientTop       =   720
   ClientWidth     =   11190
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   11190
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
      Height          =   1335
      Left            =   8040
      TabIndex        =   17
      Top             =   6240
      Width           =   1575
      Begin VB.OptionButton optPlotType 
         Caption         =   "Plot Data"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   960
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Gradient"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton optPlotType 
         Caption         =   "Horner Plot"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9840
      TabIndex        =   4
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh"
      Height          =   375
      Left            =   9840
      TabIndex        =   3
      Top             =   6360
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Returned Data"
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
      Left            =   240
      TabIndex        =   1
      Top             =   6240
      Width           =   7695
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   960
         Width           =   1095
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   600
         Width           =   1095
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   240
         Width           =   1095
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
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   960
         Width           =   1095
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
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   600
         Width           =   1095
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
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label6 
         Caption         =   "Shell Gradient °C/100 :"
         Height          =   255
         Left            =   3960
         TabIndex        =   13
         Top             =   960
         Width           =   2295
      End
      Begin VB.Label Label5 
         Caption         =   "Horner Mod. Gradient °C/100m :"
         Height          =   255
         Left            =   3960
         TabIndex        =   12
         Top             =   600
         Width           =   2295
      End
      Begin VB.Label Label4 
         Caption         =   "Horner Gradient °C/100m :"
         Height          =   255
         Left            =   3960
         TabIndex        =   11
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label Label3 
         Caption         =   "Extrap. Shell Method BHT °C:"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   960
         Width           =   2535
      End
      Begin VB.Label Label2 
         Caption         =   "Extrap. Horner Modified BHT °C:"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   2535
      End
      Begin VB.Label Label1 
         Caption         =   "Extrap. Horner BHT °C :"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   2295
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
      Left            =   240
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
Dim xlsChart As Excel.Chart
Dim xlsWorkBook As Excel.Workbook
Dim xlsSheet As Excel.Worksheet

Private Sub btnClose_Click()
Hide
End Sub

Private Sub btnRefresh_Click()
Dim dbTemp As Database
Dim rsTempData As Recordset
Dim rsGas As Recordset
Dim rsOil As Recordset
Dim rsOutlier As Recordset
Dim rsHydro As Recordset
Dim rsWell As Recordset
Dim rsMudCheck As Recordset
Dim i As Integer
Dim sSQL As String
Dim lCurrentLoggingSuite, lSeaBedTemp, lWaterDepth, lLoggersDepth, lDateDiff As Long
Dim lCurrentLoggingSuiteID, lMudSelect, T, Tx  As Long
Dim iRow, iTop, iBottom As Integer
Dim iColumn As Integer
Dim iCount As Integer
Dim lRigRT As Long
Dim dDateMudCheck, dLoggingDate As Date

On Error GoTo RefreshError
ShowStatus ("Setting up chart data...")
Screen.MousePointer = vbHourglass
lCurrentLoggingSuite = frmLoggingSuite.dsLoggingSuite.Recordset.Fields("Suite").Value
lCurrentLoggingSuiteID = frmLoggingSuite.dsLoggingSuite.Recordset.Fields("WHAuto").Value
dLoggingDate = frmLoggingSuite.dsLoggingSuite.Recordset.Fields("Date").Value
lSeaBedTemp = frmLoggingSuite.dsLoggingSuite.Recordset.Fields("Surface Temp").Value
lLoggersDepth = frmLoggingSuite.dsLoggingSuite.Recordset.Fields("Loggers Depth").Value

Set dbTemp = Workspaces(0).OpenDatabase(sDBPathName)
sSQL = "SELECT * FROM [Well Table] WHERE [Sequence] = " & WellID
Set rsWell = dbTemp.OpenRecordset(sSQL)
lRigRT = rsWell.Fields("Rig RT Above Datum").Value
lWaterDepth = rsWell.Fields("Water Depth").Value

Set rsWell = Nothing
sSQL = "SELECT [Wireline Mud Table].WHAuto, [Wireline Mud Table].[WMAuto]" _
        & " From [Wireline Mud Table]" _
        & " WHERE ((([Wireline Mud Table].WHAuto)= " & lCurrentLoggingSuiteID & "))"
Set rsTempData = dbTemp.OpenRecordset(sSQL)
If rsTempData.EOF Then
    MsgBox ("No Data to Plot!")
    Exit Sub
End If
rsTempData.MoveLast
If rsTempData.RecordCount > 1 Then
    'MsgBox ("More than 1 set of data exists")
    If DOLOAD Then
        Load frmMudSelect
    End If
    frmMudSelect.Initialise
    If RetVal = OK Then
        ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        frmMudSelect.Show vbModal
        If RetVal = OK Then
            'Get the Mud AutoNumber
            lMudSelect = frmMudSelect.dsMudSelect.Recordset.Fields("WMAuto").Value
            Unload frmMudSelect
        Else
            ShowStatus "Ready..."
            Screen.MousePointer = vbDefault
            lMudSelect = 0
            MsgBox "No data returned.", vbOKOnly + vbInformation
            Unload frmMudSelect
        End If
    Else
        'ShowStatus "Ready..."
        Screen.MousePointer = vbDefault
        MsgBox "No Logging Suites exist for this well", vbOKOnly + vbInformation, "No Logging Suites"
        Unload frmMudSelect
    End If
ElseIf rsTempData.RecordCount = 1 Then
    lMudSelect = rsTempData.Fields("WMAuto").Value
End If
Screen.MousePointer = vbHourglass
Set rsTempData = Nothing
sSQL = "SELECT [Wireline Run Table].WRAuto, [Wireline Run Table].WHAuto, " _
        & " [Wireline Run Table].[Run Number], [Wireline Run Table].[Max BHT]," _
        & " [Wireline Run Table].MaxBHTDepth, [Wireline Run Table].[Date Mud Check]," _
        & " [Wireline Mud Table].[Date Time Circ Stopped], [Wireline Mud Table].[Circ Time]," _
        & " [Wireline Mud Table].[WMAuto]," _
        & " [Wireline Run Table].[Date Time On Bottom]" _
        & " FROM [Wireline Header Table] INNER JOIN ([Wireline Mud Table] INNER JOIN " _
        & " [Wireline Run Table] ON [Wireline Mud Table].[Date Mud Check] = " _
        & " [Wireline Run Table].[Date Mud Check]) ON ([Wireline Header Table].WHAuto = " _
        & " [Wireline Run Table].WHAuto) AND ([Wireline Header Table].WHAuto = " _
        & " [Wireline Mud Table].WHAuto)" _
        & " WHERE ((([Wireline Run Table].WHAuto)= " & lCurrentLoggingSuiteID & ")" _
        & " AND (([Wireline Mud Table].[WMAuto]) = " & lMudSelect & ")" _
        & " AND (([Wireline Run Table].[Useforhorner]) = True" & "))" _
        & " ORDER BY [Wireline Run Table].[Run Number]"

Set rsTempData = dbTemp.OpenRecordset(sSQL)


ShowStatus ("Setting up Excel spreadsheet to receive data...")
OLE1.UpdateOptions = 2


With xlsWorkBook.Sheets("horner_Data")
On Error Resume Next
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
End With
With xlsWorkBook.Sheets("horner_data")
    .Activate
    .Range("Well").Value = Trim(sWellName)
    .Range("DAte").Value = dLoggingDate
    .Range("Suite").Value = lCurrentLoggingSuite
    .Range("SBAT").Value = lSeaBedTemp
    .Range("Water_depth").Value = lWaterDepth
    .Range("RTE").Value = lRigRT
    .Range("Log_Depth").Value = lLoggersDepth
End With
'Set the cursor to the first cell
iRow = 9
iColumn = 2
ShowStatus ("Populating Excel spreadsheet with data...")
With xlsWorkBook.Sheets("Horner_Data")
.Activate
Do While Not rsTempData.EOF
    Tx = rsTempData.Fields("Circ Time").Value
    lDateDiff = (DateDiff("s", rsTempData.Fields("Date Time Circ Stopped").Value, _
                rsTempData.Fields("Date Time On Bottom").Value)) / 3600
    .Cells(iRow, iColumn).Value = rsTempData.Fields("MaxBHTDepth").Value
    .Cells(iRow, iColumn + 1).Value = rsTempData.Fields("Max BHT").Value
    .Cells(iRow, iColumn + 2).Value = lDateDiff
    .Cells(iRow, iColumn + 3).Value = Tx
    .Cells(iRow, iColumn + 4).Value = lDateDiff / (Tx + lDateDiff)
    iRow = iRow + 1
    rsTempData.MoveNext
Loop
End With

ShowStatus ("Retrieving data...")
With xlsWorkBook.Sheets("horner_Data")
    txtExtrapHornerBHT.Text = Format(Str$(.Range("BHT_Horner").Value), "#####.##")
    txtHornerModBHT.Text = Format(Str$(.Range("BHT_Modified").Value), "#####.##")
    txtShellBHT.Text = Format(Str$(.Range("Shell_corr_Temp").Value), "#####.##")
    txtHornerGradient.Text = Format(Str$(.Range("Horner_Gradient").Value), "#####.##")
    txtHornerModGradient.Text = Format(Str$(.Range("Horner_Mod_Gradient").Value), "#####.##")
    txtShellGradient.Text = Format(Str$(.Range("Shell_Gradient").Value), "#####.##")
End With
With xlsWorkBook.Sheets("horner_plot")
    .Activate
    .HasTitle = True
    .ChartTitle.Text = Trim(sWellName) & " -  WIRELINE HORNER PLOT"
End With
OLE1.Update
OLE1.Refresh
    
ShowStatus ("Ready")
Screen.MousePointer = vbDefault
Exit Sub

RefreshError:
MsgBox "A Refresh error has occurred : " & "Error # " & Err.Number _
        & " - " & Err.Description, 48, "Refresh Error"
ShowStatus ("")
Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Load()
On Error GoTo LoadError
ShowStatus ("Loading Excel Objects...")
Set xlsWorkBook = GetObject(sDBPath & "horner.xls")
Set xlsChart = xlsWorkBook.Charts("horner_plot")
ShowStatus ("Updating OLE links...")
OLE1.SourceDoc = sDBPath & "Horner.xls"
OLE1.CreateLink sDBPath & "Horner.xls"
xlsWorkBook.Sheets("horner_plot").Activate
btnRefresh_Click
OLE1.Update
OLE1.Refresh
Exit Sub

LoadError:
MsgBox "A Load error has occurred : " & "Error # " & Err.Number _
        & " - " & Err.Description, 48, "Load Error"
ShowStatus ("")
Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set xlsChart = Nothing
Set xlsWorkBook = Nothing
Set rsTempData = Nothing
End Sub

Private Sub optPlotType_Click(Index As Integer)

If Index = 0 Then
    xlsWorkBook.Sheets("horner_plot").Activate
    OLE1.SizeMode = 1
    OLE1.Update
ElseIf Index = 1 Then
    xlsWorkBook.Sheets("gradient").Activate
    OLE1.SizeMode = 1
    OLE1.Update
ElseIf Index = 2 Then
    xlsWorkBook.Sheets("horner_data").Activate
    'xlsWorkBook.Sheets("horner_data").Range("Well").Select
    OLE1.SizeMode = 1
    OLE1.Update
End If
End Sub

