VERSION 5.00
Begin VB.Form frmWLPressureChart 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Pressure Data - Graph"
   ClientHeight    =   8280
   ClientLeft      =   435
   ClientTop       =   435
   ClientWidth     =   10650
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8280
   ScaleWidth      =   10650
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Caption         =   "Gradients"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   4
      Top             =   6720
      Width           =   9135
      Begin VB.Label lblEquivMudWt 
         Caption         =   "Equiv. Mud Wt. (x)  ="
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6120
         TabIndex        =   18
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label lblMudWeight 
         Caption         =   "Mud Weight (x)  ="
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6120
         TabIndex        =   17
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblHydrostaticGradient 
         Caption         =   "Hydrostatic Gradient (x) ="
         ForeColor       =   &H00404080&
         Height          =   255
         Left            =   3000
         TabIndex        =   16
         Top             =   480
         Width           =   2175
      End
      Begin VB.Label lblOutlierGradient 
         Caption         =   "Outlier Gradient (x) ="
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3000
         TabIndex        =   15
         Top             =   240
         Width           =   2175
      End
      Begin VB.Label lblWaterGradient 
         Caption         =   "Water Gradient (x) ="
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label lblOilGradient 
         Caption         =   "Oil Gradient (x)  ="
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   480
         Width           =   1815
      End
      Begin VB.Label lblGasGradient 
         Caption         =   "Gas Gradient (x)  ="
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   150
         TabIndex        =   12
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label lblOutliers 
         Alignment       =   1  'Right Justify
         Caption         =   "Outlier Gradient"
         Height          =   255
         Left            =   5160
         TabIndex        =   11
         Tag             =   "Outlier Gradient"
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblMW 
         Alignment       =   1  'Right Justify
         Caption         =   "Measured Mud Weight ="
         Height          =   255
         Left            =   7800
         TabIndex        =   10
         Tag             =   "Mud Weight"
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblEMW 
         Alignment       =   1  'Right Justify
         Caption         =   "Calculated Mud Weight ="
         Height          =   255
         Left            =   7830
         TabIndex        =   9
         Tag             =   "Equivelent Mud Weight"
         Top             =   480
         Width           =   615
      End
      Begin VB.Label lblHydro 
         Alignment       =   1  'Right Justify
         Caption         =   "Hydrostatic Gradient = "
         ForeColor       =   &H00404080&
         Height          =   255
         Left            =   5160
         TabIndex        =   8
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lblOil 
         Alignment       =   1  'Right Justify
         Caption         =   "Oil Gradient = "
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   1800
         TabIndex        =   7
         Tag             =   "Oil Gradient"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lblGas 
         Alignment       =   1  'Right Justify
         Caption         =   "Gas"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1800
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblWater 
         Alignment       =   1  'Right Justify
         Caption         =   "Water Gradient = "
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   1800
         TabIndex        =   5
         Tag             =   "Water Gradient"
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh Chart"
      Height          =   375
      Left            =   9360
      TabIndex        =   3
      Tag             =   "Click Refresh to update the Display"
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Pressure Chart"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6495
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   10335
      Begin VB.CheckBox chkAxis 
         Caption         =   "Auto Scale Y Axis"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   21
         Top             =   6120
         Width           =   2295
      End
      Begin VB.CheckBox chkAxis 
         Caption         =   "Auto Scale X Axis"
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   20
         Top             =   6120
         Width           =   1695
      End
      Begin VB.OLE OLE1 
         Class           =   "Excel.Sheet.8"
         Height          =   5775
         Left            =   120
         SizeMode        =   3  'Zoom
         TabIndex        =   2
         Tag             =   "Double click to edit chart"
         Top             =   240
         UpdateOptions   =   2  'Manual
         Width           =   10035
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9360
      TabIndex        =   0
      Tag             =   "Close the form"
      Top             =   7440
      Width           =   1095
   End
   Begin VB.Label lblHelp 
      Height          =   375
      Left            =   120
      TabIndex        =   19
      Top             =   7920
      Width           =   9135
   End
End
Attribute VB_Name = "frmWLPressureChart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim xlsChart As Excel.Chart
Dim xlsWorkBook As Excel.Workbook
Dim xlsSheet As Excel.Worksheet
Dim rsStats As ADODB.Recordset
Dim rsHydroStat As ADODB.Recordset
Dim objField As ADODB.Field

'Dim rsWater As adodb.Recordset
'Dim rsGas As adodb.Recordset
'Dim rsOil As adodb.Recordset
'Dim rsOutlier As adodb.Recordset
'Dim rsHydro As adodb.Recordset

'use one recordset with filters, instead of those above
Dim rsGOHOW As ADODB.Recordset
Dim rsPressures As ADODB.Recordset
Dim rsPressureHeader As ADODB.Recordset
Dim rsWell As ADODB.Recordset
Dim rsMudCheck As ADODB.Recordset
Dim rsLogos As ADODB.Recordset
Dim sLogoPath As String
Dim ReportName As String
Dim lCurrentLoggingRun As String
Dim cu As UOM
Dim stbl As String


Private Sub btnClose_Click()
'frmWLPressureData.dsPressures.Recordset.Fields("plot").Value = OLE1.o
Unload Me
End Sub

Private Sub btnClose_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = btnClose.Tag
End Sub

Private Sub btnRefresh_Click()
On Error GoTo err_handler

Dim i As Integer
Dim ssql As String
Dim sPD As String
Dim sPH As String
Dim lCurrentLoggingRun As String
Dim iRow As Integer
Dim iColumn As Integer
Dim icount As Integer
Dim lRigRT As Long
Dim dDateMudCheck As Date
Dim x As Variant
Dim stbl As String
Dim fld As ADODB.Field
Dim nPressureCount As Long
Dim sMsg As String
Dim sCurrentSuite As String, sCurrentRun As String, sExportFileName As String

sCurrentSuite = frmWLPressureHeader.SuiteNo
sCurrentRun = frmWLPressureHeader.RunNo
sExportFileName = Trim(sWellName) & "_Suite-" & sCurrentSuite & "_Run-" & sCurrentRun & "_Pressure_Data"
ShowStatus ("Loading Excel Objects...")
Set xlsWorkBook = GetObject(sDBPath & "WLPressures.xls")
ShowStatus ("Updating OLE links...")
OLE1.SourceDoc = sDBPath & "WLPressures.xls"
OLE1.CreateLink sDBPath & "WLPressures.xls"
xlsWorkBook.Sheets("Chart").Activate
OLE1.Update
OLE1.Refresh


stbl = "Wireline_Pressure_Data_Table"


ShowStatus ("Setting up chart data...")
Screen.MousePointer = vbHourglass


'SETUP SQL STATEMENTS
ssql = "SELECT * FROM Well_Table WHERE Well_Table.Seq = '" & WellID & "'"
If cnRweb.State <> adStateOpen Then
    cnRweb.Open
End If
rsWell.Open ssql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsWell.ActiveConnection = Nothing

lRigRT = rsWell.Fields("Rig_RT_above_Datum").Value
'rsWell.Close
  
lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
lCurrentLoggingSuite = frmWLPressureHeader.lCurrentLoggingSuite
ssql = "SELECT Wireline_Pressure_Data_Table.FSIP_psia,PreTest_Depth_TVDSS, " _
    & " Hydrostatic_before_psia, Water_Point, Gas_point, Oil_Point, Outlier_point " _
    & " FROM Wireline_Pressure_Data_Table " _
    & " Where (Wireline_Pressure_Data_Table.WRAuto = '" & lCurrentLoggingRun & "')" _
    & " ORDER BY Wireline_Pressure_Data_Table.PreTest_Depth_TVDSS "
    
rsGOHOW.Open ssql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
Set rsGOHOW.ActiveConnection = Nothing
  

'Create the Pressure Data Recordset.
sPD = "SELECT Pretest_Number, PreTest_Depth_MD, PreTest_Depth_TVDSS, Hydrostatic_before_psia," _
    & " IFP_psia, FSIP_psia, Hydrostatic_After_psia, Gauge_Temperature,Mobility, Comments" _
    & " FROM Wireline_Pressure_Data_Table" _
    & " WHERE WRAuto = '" & lCurrentLoggingRun & "'" _
    & " ORDER BY PreTest_Depth_MD"
Set rsPressures = New ADODB.Recordset
rsPressures.Open sPD, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
Set rsPressures.ActiveConnection = Nothing


'Create the Pressure Header Recordset.
sPH = "SELECT Wireline_Pressure_Header_Table.*" _
    & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON" _
    & " Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) INNER JOIN" _
    & " Wireline_Pressure_Header_Table ON Wireline_Run_Table.WRAuto = " _
    & " Wireline_Pressure_Header_Table.WRAuto" _
    & " Where (((Wireline_Pressure_Header_Table.WRAuto) = '" & lCurrentLoggingRun & "'))"
Set rsPressureHeader = New ADODB.Recordset
rsPressureHeader.Open sPH, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
Set rsPressureHeader.ActiveConnection = Nothing
    
  
ShowStatus ("Setting up Excel spreadsheet to receive data...")

'Set up the Chart Data Sheet
OLE1.UpdateOptions = 2
With xlsWorkBook.Sheets("chart_Data")
    .Activate
    'Before Filling Cells with data, Clear the named ranges
    .Range("Oil").ClearContents
    .Range("Gas").ClearContents
    .Range("Water").ClearContents
    .Range("Outlier").ClearContents
    .Range("Hydrostatic").ClearContents
    '.Range("WaterGradient").ClearContents
End With

' Set the cursor to the first cell
iRow = 3
iColumn = 3
' Fill Column C with Pressure Data (X Series)
' Fill Column D with the TVDSS depths (Y Series)
ShowStatus ("Populating Excel spreadsheet with data...")
With xlsWorkBook.Sheets("Chart_Data")
    rsGOHOW.Filter = "Water_Point = 1"
    Do While Not rsGOHOW.EOF  'rsWater.EOF
      .Cells(iRow, 2).Value = "Water Series"
      
      Set fld = rsGOHOW.Fields("FSIP_psia")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn).Value = x 'rsGOHOW.Fields("FSIP_psia").Value
      
      Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn + 1).Value = x 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      
      iRow = iRow + 1
      rsGOHOW.MoveNext        'rsWater.MoveNext
      
    Loop

    iRow = 3
    iColumn = 7
    rsGOHOW.Filter = "Gas_Point = 1"
    Do While Not rsGOHOW.EOF
    '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
    '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      Set fld = rsGOHOW.Fields("FSIP_psia")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn).Value = x 'rsGOHOW.Fields("FSIP_psia").Value
      
      Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn + 1).Value = x 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      iRow = iRow + 1
      rsGOHOW.MoveNext
    Loop

    iRow = 3
    iColumn = 11
    rsGOHOW.Filter = "Oil_Point = 1"
    Do While Not rsGOHOW.EOF
    '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
    '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      
      Set fld = rsGOHOW.Fields("FSIP_psia")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn).Value = x 'rsGOHOW.Fields("FSIP_psia").Value
      
      Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn + 1).Value = x 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      iRow = iRow + 1
      rsGOHOW.MoveNext
    Loop

    iRow = 3
    iColumn = 15
    rsGOHOW.Filter = "Outlier_Point = 1"
    Do While Not rsGOHOW.EOF
    '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("FSIP_psia").Value
    '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
      Set fld = rsGOHOW.Fields("FSIP_psia")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn).Value = x 'rsGOHOW.Fields("FSIP_psia").Value
      
      Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
      x = cu.getX(stbl, fld.Name, fld.Value)
      .Cells(iRow, iColumn + 1).Value = x 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
    
      iRow = iRow + 1
      rsGOHOW.MoveNext
    Loop
End With

iRow = 3
iColumn = 19
' Fill Column C with Pressure Data (X Series)
' Fill Column D with the TVDSS depths (Y Series)
With xlsWorkBook.Sheets("Chart_Data")
  rsGOHOW.Filter = ""
  Do While Not rsGOHOW.EOF
  '  .Cells(iRow, iColumn).Value = rsGOHOW.Fields("Hydrostatic_before_psia").Value
  '  .Cells(iRow, iColumn + 1).Value = rsGOHOW.Fields("PreTest_Depth_TVDSS").Value '+ lRigRT
    Set fld = rsGOHOW.Fields("Hydrostatic_before_psia")
    x = cu.getX(stbl, fld.Name, fld.Value)
    .Cells(iRow, iColumn).Value = x 'rsGOHOW.Fields("FSIP_psia").Value
    
    Set fld = rsGOHOW.Fields("PreTest_Depth_TVDSS")
    x = cu.getX(stbl, fld.Name, fld.Value)
    .Cells(iRow, iColumn + 1).Value = x 'rsGOHOW.Fields("PreTest_Depth_TVDSS").Value
    iRow = iRow + 1
    rsGOHOW.MoveNext
  Loop
End With
  
' xlsWorkBook.Names.Add Name:="Water", RefersTo:="=Chart_Data!$C$3:$D$" & iRow & " & Chr(34) & "
' xlsWorkBook.Sheets("Chart").Activate
' xlsWorkBook.Sheets("Chart").SeriesCollection.Add Source:=xlsWorkBook.Sheets("Chart_Data").Range("Water")

rsGOHOW.Close

ShowStatus ("Retrieving gradient and mud data...")
' Get the Current Mud_Weight

dDateMudCheck = IIf(IsNull(frmWLPressureHeader.dDateMudCheck), "", Format(frmWLPressureHeader.dDateMudCheck, "mm/dd/yyyy"))

ssql = "SELECT Wireline_Mud_Table.Mud_Weight " _
  & " FROM Wireline_Header_Table INNER JOIN Wireline_Mud_Table ON " _
  & " Wireline_Header_Table.WHAuto = Wireline_Mud_Table.WHAuto" _
  & " Where (((Wireline_Mud_Table.WHAuto) = '" & lCurrentLoggingSuite & "')" _
  & " And ((Wireline_Mud_Table.Date_Mud_Check) = '" _
  & Format(dDateMudCheck, "DD-MMM-YYYY") & "'))"
  
' Set rsMudCheck = dbTemp.OpenRecordset(sSQL, dbOpenForwardOnly)
rsMudCheck.Open ssql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
Set rsMudCheck.ActiveConnection = Nothing
If cnRweb.State <> adStateClosed Then
  cnRweb.Close
End If

' Get the calculated results for the Gradient labels.
On Error Resume Next
With xlsWorkBook.Sheets("Chart_Data")
   'X = cu.getX(stbl, "water_gradient", .Range("E3").Value)
   lblWater.Caption = Format(.Range("E3").Value, "#0.000")

   'X = cu.getX(stbl, "gas_gradient", .Range("I3").Value)
   lblGas.Caption = Format(.Range("I3").Value, "#0.000")
 
   'X = cu.getX(stbl, "oil_gradient", .Range("M3").Value)
   lblOil.Caption = Format(.Range("M3").Value, "#0.000")
   
   'X = cu.getX(stbl, "oil_gradient", .Range("Q3").Value)
   lblOutliers.Caption = Format(.Range("Q3").Value, "#0.000")

   'X = cu.getX(stbl, "hydro_gradient", .Range("U3").Value)
   lblHydro.Caption = Format(.Range("U3").Value, "#0.000")
   
   'X = cu.getX("Wireline_Mud_Table", "Mud_Weight", .Range("W3").Value)
   lblEMW.Caption = Format(.Range("W3").Value, "#0.000")

   If rsMudCheck.RecordCount > 0 Then
     x = cu.getX("Wireline_Mud_Table", "Mud_Weight", _
       rsMudCheck.Fields("Mud_Weight").Value)
     lblMW.Caption = Format(x, "0.00")
End If
    
End With
On Error GoTo err_handler
  
'Setup the Chart
rsMudCheck.Close
Load_Logos
sLogoPath = ""
Call BlobToFile(rsLogos!logoObject, sLogoPath)
Dim Left As Integer, Top As Integer, Width As Integer, Height As Integer
Dim objSheet As Excel.Worksheet
xlsWorkBook.Sheets("Pressure_Data").Activate
Set xlsChart = xlsWorkBook.Sheets("Chart")
Set objSheet = xlsWorkBook.Sheets("Pressure_Data")
Left = rsLogos.Fields("LogoObject2Left")
Top = rsLogos.Fields("LogoObject2Top")
Width = rsLogos.Fields("LogoWidth") * (rsLogos.Fields("LogoObject2_X_Aspect_Ratio") / 100)
Height = rsLogos.Fields("LogoHeight") * (rsLogos.Fields("LogoObject2_Y_Aspect_Ratio") / 100)
xlsWorkBook.Sheets("Pressure_Data").Activate
xlsWorkBook.Application.Visible = True
xlsWorkBook.Windows(1).Visible = True
xlsWorkBook.Application.WindowState = xlMinimized
With xlsWorkBook.Sheets("Chart")
    .Activate
    .HasTitle = True
    .Axes(xlCategory).AxisTitle.Caption = "Pressure (" & cu.Label(stbl, "FSIP_psia") & "a)"
    .Axes(xlValue).AxisTitle.Caption = "Depth (" & cu.Label(stbl, "PreTest_Depth_TVDSS") & " TVDSS)"
    .ChartTitle.Text = Trim(sWellName) & " -  WIRELINE PRESSURE DATA"
    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
End With

'Setup the Pressure Data Chart
With xlsWorkBook.Sheets("Pressure_Data")
    .Range("PressureData").ClearContents
    .Cells(2, 3).Value = rsWell.Fields("Well").Value
    .Cells(3, 3).Value = Date
    .Cells(4, 3).Value = sCurrentSuite
    .Cells(2, 7).Value = "RUN # : " & sCurrentRun 'sLoggingRun
    .Cells(3, 7).Value = "Tool_Type : " & rsPressureHeader.Fields("Tool_Type").Value
    .Cells(4, 7).Value = "TOOL CONFIG : " & rsPressureHeader.Fields("Tool_Configuration").Value
End With

iRow = 5
iColumn = 3
rsPressures.MoveLast
rsPressures.MoveFirst
Dim HeaderArray As Variant
HeaderArray = Array("PreTest_Depth_MD", "PreTest_Depth_TVDSS", "Hydrostatic_before_psia", _
            "IFP_psia", "FSIP_psia", "Hydrostatic_After_psia", "Gauge_Temperature", "Mobility")
With xlsWorkBook.Sheets("Pressure_Data")
    .Range("HeaderLabels").ClearContents
    .Cells(5, 3).Value = "Pre-Test Depth" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(0))) & " MDRT)"
    .Cells(5, 4).Value = "Pre-Test Depth" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(1))) & " TVDSS)"
    .Cells(5, 5).Value = "Hydro. Before" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(2))) & "a)"
    .Cells(5, 6).Value = "IFP" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(3))) & "a)"
    .Cells(5, 7).Value = "FSIP" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(4))) & "a)"
    .Cells(5, 8).Value = "Hydro. After" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(5))) & "a)"
    .Cells(5, 9).Value = "Guage Temp." & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(6))) & ")"
    .Cells(5, 10).Value = "Mobility" & vbLf & "(" & cu.Label(stbl, CStr(HeaderArray(7))) & ")"
End With
With objSheet
    .Activate
    .Visible = xlSheetVisible
    .Shapes.AddPicture sLogoPath, msoFalse, msoCTrue, Left, Top, Width, Height
End With

iRow = 6
iColumn = 2
With xlsWorkBook.Sheets("Pressure_Data")
    Do While Not rsPressures.EOF
    'sMsg = "Exporting is " & Format(rsPressures.PercentPosition, "##0") & "% Complete."
    'sMsg = "Exporting is " & Format((rsPressures.AbsolutePosition / nPressureCount) * 100, "##0") & "% Complete."
    ShowStatus (sMsg)
    For Each objField In rsPressures.Fields
        'Debug.Print fldLoop.Name
        'If fldLoop.OrdinalPosition > 6 Then
        If objField.Name <> "Pretest_Number" And objField.Name <> "Comments" Then
            x = cu.getX(stbl, objField.Name, objField.Value)
            .Cells(iRow, iColumn).Value = Format(x, "0.0")
            iColumn = iColumn + 1
        Else
            .Cells(iRow, iColumn).Value = objField.Value
            iColumn = iColumn + 1
        End If
    Next
    iColumn = 2
    iRow = iRow + 1
    rsPressures.MoveNext
    Loop
End With


xlsWorkBook.Sheets("Chart").Activate
OLE1.Update
OLE1.Refresh
  
ShowStatus ("Ready")
Screen.MousePointer = vbDefault


'RefreshError:
'MsgBox "A Refresh error has occurred : " & "Error # " & Err.Number _
'        & " - " & Err.Description, 48, "Refresh Error"
'ShowStatus ("")
'Screen.MousePointer = vbDefault

  
exit_sub:
  rsWell.Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnRefresh_Click"
  
  Resume exit_sub
  
End Sub

Private Sub btnRefresh_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = btnRefresh.Tag
End Sub

Private Sub chkAxis_Click(Index As Integer)
Dim x As Double
Dim y As Double
x = xlsWorkBook.Sheets("Chart").Axes(xlCategory).MajorUnit
y = xlsWorkBook.Sheets("Chart").Axes(xlCategory).MinorUnit

If Index = 1 Then
    If chkAxis(Index).Value = 1 Then
        With xlsWorkBook.Sheets("Chart")
            .Activate
            .Axes(xlCategory).MinimumScaleIsAuto = True
            .Axes(xlCategory).MaximumScaleIsAuto = True
            '.Axes(xlCategory).MinimumScale = Round(((cu.getX(stbl, "FSIP_psia", rsStats.Fields("MinPress").Value)) / y), 0) * y - y
            '.Axes(xlCategory).MaximumScale = Round(((cu.getX(stbl, "FSIP_psia", rsStats.Fields("MaxPress").Value)) / y), 0) * y + y
        End With
    ElseIf chkAxis(Index).Value = 0 Then
        With xlsWorkBook.Sheets("Chart")
            .Activate
            .Axes(xlCategory).MinimumScaleIsAuto = False
            .Axes(xlCategory).MaximumScaleIsAuto = False
            .Axes(xlCategory).MinimumScale = Round(((cu.getX(stbl, "FSIP_psia", rsStats.Fields("MinPress").Value)) / y), 0) * y - y
            .Axes(xlCategory).MaximumScale = Round(((cu.getX(stbl, "Hydrostatic_after_psia", rsHydroStat.Fields("MaxHydroBeforePress").Value)) / y), 0) * y + y
        End With
    End If
ElseIf Index = 0 Then
    If chkAxis(Index).Value = 1 Then
        With xlsWorkBook.Sheets("Chart")
            .Activate
            .Axes(xlValue).MinimumScaleIsAuto = True
            .Axes(xlValue).MaximumScaleIsAuto = True
            '.Axes(xlValue).MinimumScale = Round(((cu.getX(stbl, "PreTest_Depth_TVDSS", rsStats.Fields("MinDepth").Value)) / y), 0) * y - y
            '.Axes(xlValue).MaximumScale = Round(((cu.getX(stbl, "PreTest_Depth_TVDSS", rsStats.Fields("MaxDepth").Value)) / y), 0) * y + y
        End With
    ElseIf chkAxis(Index).Value = 0 Then
        With xlsWorkBook.Sheets("Chart")
            .Activate
            .Axes(xlValue).MinimumScaleIsAuto = False
            .Axes(xlValue).MaximumScaleIsAuto = False
            .Axes(xlValue).MinimumScale = Round(((cu.getX(stbl, "PreTest_Depth_TVDSS", rsStats.Fields("MinDepth").Value)) / y), 0) * y - y
            .Axes(xlValue).MaximumScale = Round(((cu.getX(stbl, "PreTest_Depth_TVDSS", rsStats.Fields("MaxDepth").Value)) / y), 0) * y + y
        End With
    End If
End If
OLE1.Update
OLE1.Refresh


End Sub

Private Sub Form_Load()
On Error GoTo err_handler

  Dim ssql As String
  Dim fEdit As Variant
  Dim lbl As String
  Dim sCap As String
  Dim i As Integer
  Dim fNames As Variant
  Dim thisfld  As String
 
  
  

' Set dbTemp = Workspaces(0).OpenDatabase(sdbpathname)

' initialise recordsets
  Set cu = frmWLPressureHeader.cu
  stbl = "Wireline_Pressure_Data_Table"
  
  Set rsGOHOW = New ADODB.Recordset
  Set rsWell = New ADODB.Recordset
  Set rsMudCheck = New ADODB.Recordset
  Set rsHydroStat = New ADODB.Recordset
  rsGOHOW.CursorLocation = adUseClient
  rsWell.CursorLocation = adUseClient
  rsMudCheck.CursorLocation = adUseClient
  rsHydroStat.CursorLocation = adUseClient

  lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
  
  ssql = "SELECT Min([PreTest_Depth_TVDSS]) AS MinDepth, Max([PreTest_Depth_TVDSS])" _
    & " AS MaxDepth, Min(FSIP_psia) AS MinPress, Max(Hydrostatic_After_psia) AS MaxPress" _
    & " From Wireline_Pressure_Data_Table" _
    & " WHERE (((Wireline_Pressure_Data_Table.WRAuto)= '" & lCurrentLoggingRun _
    & "') And ((Wireline_Pressure_Data_Table.Gas_Point)=1)) OR " _
    & " (((Wireline_Pressure_Data_Table.Oil_Point)=1)) OR " _
    & " (((Wireline_Pressure_Data_Table.Water_Point)=1)) OR " _
    & " (((Wireline_Pressure_Data_Table.Outlier_Point)=1))"
  
' Set rsStats = dbTemp.OpenRecordset(sSQL, dbOpenForwardOnly)
  Set rsStats = New ADODB.Recordset
  rsStats.CursorLocation = adUseClient
  If cnRweb.State <> adStateOpen Then
    cnRweb.Open
  End If
  rsStats.Open ssql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rsStats.ActiveConnection = Nothing
  
  ssql = "SELECT Max([HydroStatic_Before_psia])" _
    & " AS MaxHydroBeforePress" _
    & " From Wireline_Pressure_Data_Table" _
    & " WHERE Wireline_Pressure_Data_Table.WRAuto = '" & lCurrentLoggingRun & "'"
  
  rsHydroStat.Open ssql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rsHydroStat.ActiveConnection = Nothing
  
  If cnRweb.State <> adStateClosed Then
    cnRweb.Close
  End If
  

  fEdit = Array("lblGasGradient", "lblOilGradient", "lblWaterGradient", _
    "lblOutlierGradient", "lblHydrostaticGradient", "lblMudWeight", "lblEquivMudWt")
    
  fNames = Array("gas_gradient", "oil_gradient", "water_gradient", _
    "water_gradient", "hydro_gradient", "Mud_Weight", "Mud_Weight")
    
' UOM annotation
  For i = LBound(fEdit) To UBound(fEdit)
    lbl = fEdit(i)
    thisfld = fNames(i)
    If i < 5 Then
      sCap = Me.Controls(lbl).Caption
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label(stbl, thisfld) & Mid(sCap, InStr(sCap, "(x") + 2)
     Else
      sCap = Me.Controls(lbl).Caption
      Me.Controls(lbl).Caption = Mid(sCap, 1, InStr(sCap, "(x")) _
        & cu.Label("Wireline_Mud_Table", thisfld) & Mid(sCap, InStr(sCap, "(x") + 2)
     End If
  Next
  

  ShowStatus ("Loading Excel Objects...")
'  Set xlsWorkBook = GetObject(sDBPath & "\WLPressures.xls")
'  ShowStatus ("Updating OLE links...")
'  OLE1.SourceDoc = sDBPath & "WLPressures.xls"
'  OLE1.CreateLink sDBPath & "WLPressures.xls"
'  xlsWorkBook.Sheets("Chart").Activate
  
  btnRefresh_Click
   
  
Exit Sub

'LoadError:
'MsgBox "A Load error has occurred : " & "Error # " & Err.Number _
'        & " - " & Err.Description, 48, "Load Error"
'ShowStatus ("")
'Screen.MousePointer = vbDefault

  
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
  Resume exit_sub
  
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
xlsWorkBook.[Close] False
Set xlsChart = Nothing
Set xlsWorkBook = Nothing
'Set rsWater = Nothing
'Set rsGas = Nothing
'Set rsOil = Nothing
'Set rsOutlier = Nothing
'Set rsHydro = Nothing
If Not rsStats Is Nothing Then Set rsStats = Nothing
If Not rsPressures Is Nothing Then Set rsPressures = Nothing
If Not rsPressureHeader Is Nothing Then Set rsPressureHeader = Nothing
If Not rsGOHOW Is Nothing Then Set rsGOHOW = Nothing
If Not rsMudCheck Is Nothing Then Set rsMudCheck = Nothing
If Not rsWell Is Nothing Then Set rsWell = Nothing
If Not rsHydroStat Is Nothing Then Set rsHydroStat = Nothing
'Set dbTemp = Nothing
End Sub

Private Sub lblEMW_Click()
lblHelp.Caption = lblEMW.Tag
End Sub

Private Sub lblMW_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = lblMW.Tag
End Sub

Private Sub lblOil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = lblOil.Tag
End Sub

Private Sub lblOutliers_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = lblOutliers.Tag
End Sub

Private Sub lblWater_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = lblWater.Tag
End Sub

Private Sub OLE1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblHelp.Caption = OLE1.Tag
End Sub
Private Sub Load_Logos()
Dim ssql As String
    ReportName = "WLPressures.xls"
    ssql = "SELECT LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
        & "   LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
        & "   LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
        & " FROM Logos JOIN LU_Reports ON Logos.LogoID = LU_Reports.LogoID " _
        & " AND ReportName = " & SqlChar(ReportName)
    Set rsLogos = New ADODB.Recordset
    rsLogos.CursorLocation = adUseClient
   
    If cnRweb.State <> adStateOpen Then
        cnRweb.Open
    End If
    rsLogos.Open ssql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rsLogos.ActiveConnection = Nothing
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If

End Sub


