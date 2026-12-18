VERSION 5.00
Begin VB.Form frmGridSetup 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pressure Data - Grid Setup"
   ClientHeight    =   6435
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7935
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   75
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   7935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnHideColumn 
      Height          =   615
      Left            =   3600
      Picture         =   "GridSetup.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Hide Selected Column"
      Top             =   1320
      Width           =   735
   End
   Begin VB.CommandButton btnMakeVisible 
      Height          =   615
      Left            =   3600
      Picture         =   "GridSetup.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Make Column Visible"
      Top             =   480
      Width           =   735
   End
   Begin VB.Frame Frame2 
      Caption         =   "Hidden Columns"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Left            =   4680
      TabIndex        =   3
      Top             =   120
      Width           =   3135
      Begin VB.ListBox lstHidden 
         Height          =   5715
         Left            =   150
         Sorted          =   -1  'True
         TabIndex        =   4
         Top             =   270
         Width           =   2805
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3420
      TabIndex        =   1
      Top             =   5910
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Visible Columns"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3135
      Begin VB.ListBox lstColumns 
         Height          =   5715
         Left            =   150
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   270
         Width           =   2805
      End
   End
End
Attribute VB_Name = "frmGridSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 75
Option Explicit

'Private rsGridSetup As DAO.Recordset
'Private dbGridSetup As DAO.Database
'Private sSQL As String
Dim DataChanged As Boolean
Dim bInitialising As Boolean



Private Sub btnClose_Click()

Dim i As Integer
Dim coli As TrueDBGrid80.Column
Dim Settings As Variant
   
    On Error GoTo err_handler
    '
    ' store changes to settings file
    '
    If DataChanged Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Updating grid settings...")
        OpenSettingsRS sLocalPath
        With frmWLPressureData.dbgPressures
            ReDim Settings(0 To 3, 0 To .Columns.Count - 1)
            For i = 0 To .Columns.Count - 1
               Set coli = frmWLPressureData.dbgPressures.Columns(i)
               Settings(0, i) = App.Title
               'Settings(1, i) = "Pressure Data Grid"
               Settings(2, i) = "Visible"
               Settings(3, i) = IIf(coli.Visible, 1, 0)
                
               If frmWLPressureData.CurrentType = SWIRELINE Then
                  Settings(1, i) = "Pressure Data Grid"
               ElseIf frmWLPressureData.CurrentType = SLWD Then
                  Settings(1, i) = "LWD Pressure Data Grid"
               End If
            Next
        End With
        If frmWLPressureData.CurrentType = SWIRELINE Then
            UpdateSettingsInRS Settings, App.Title, "Pressure Data Grid", "Visible"
        ElseIf frmWLPressureData.CurrentType = SLWD Then
            UpdateSettingsInRS Settings, App.Title, "LWD Pressure Data Grid", "Visible"
        End If
        'UpdateSettingsInRS Settings, App.Title, "Pressure Data Grid", "Visible"
        SaveSettingsRS
        CloseSettingsRS
    End If
  
    Screen.MousePointer = vbDefault
    ShowStatus ("")
    Unload Me
  
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
    Resume Next 'exit_sub
    
End Sub


Private Sub btnHideColumn_Click()

Dim icol, iList As Integer
Dim coli As Object

    On Error GoTo err_handler
  
   If lstColumns.ListIndex <> -1 Then
      icol = lstColumns.ItemData(lstColumns.ListIndex)
      '5-Pretest Depth TVDSS / 18-FSIP / 21-Hydrostatic psia
      If (icol = 5) Or (icol = 18) Or (icol = 21) Then
      
         GoTo exit_sub
      End If
        
      iList = lstColumns.ListIndex
      Set coli = frmWLPressureData.dbgPressures.Columns(icol)
      coli.Visible = False
      lstHidden.AddItem lstColumns.List(iList)
      lstHidden.ItemData(lstHidden.NewIndex) = icol
      lstColumns.RemoveItem (iList)
      lstColumns.Refresh
      lstHidden.Refresh
      DataChanged = True
        ' With rsGridSetup
        '     .AddNew
        '     .Fields("Column_No").Value = iCol
        '     .Fields("Column_Name").Value = Coli.Caption
        '     .Fields("Visible").Value = 0
        '     .Update
        ' End With
   Else
      MsgBox "No Item Selected"
   End If
    
exit_sub:
   ReleaseObject coli
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnHideColumn_Click"
   Resume exit_sub
    
End Sub


Private Sub btnMakeVisible_Click()

Dim icol, iList As Integer
Dim coli As Object
  
    On Error GoTo err_handler
  
    If lstHidden.ListIndex <> -1 Then
        icol = lstHidden.ItemData(lstHidden.ListIndex)
        iList = lstHidden.ListIndex
        Set coli = frmWLPressureData.dbgPressures.Columns(icol)
        coli.Visible = True
        lstColumns.AddItem lstHidden.List(iList)
        lstColumns.ItemData(lstColumns.NewIndex) = icol
        lstHidden.RemoveItem (iList)
        lstHidden.Refresh
        lstColumns.Refresh
        DataChanged = True
        '  With rsGridSetup
        '    .FindFirst "Column_No = " & Str$(iCol)
        '    If .NoMatch Then
        '      MsgBox "Item not Found and can not be deleted"
        '    Else
        '      .Delete
        '    End If
        '  End With
    Else
        MsgBox "No Item Selected"
    End If
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnMakeVisible_Click"
    Resume exit_sub
    
End Sub


Private Sub Form_Activate()
    lstColumns.SetFocus
End Sub


Private Sub Form_Load()
Dim i As Integer
Dim Colx As Object
Dim sName As String
Dim sViewName As String
  
    On Error GoTo err_handler
    
    FontFormControls Me
    
    lstColumns.Clear
    lstHidden.Clear
    bInitialising = True
    
    DataChanged = False
    
     
    With frmWLPressureData.dbgPressures
        For i = 0 To .Columns.Count - 1
            Set Colx = .Columns(i)
            sName = Colx.Caption
            
            If sName <> "" And sName <> "Gas Series" And sName <> "Oil Series" And sName <> "Water Series" And sName <> "Outlier Series" Then  'And sName <> "OFA Colour" And sName <> "OFA Fluid Type" Then
               
                If .Columns(i).Visible Or (i = 5) Or (i = 18) Or (i = 21) Then '5-Pretest Depth TVDSS / 18-FSIP / 21-Hydrostatic psia
                    'For Field LWD
                    If InStr(sName, "Well Deviation") Or sName = "Test Type" Or InStr(sName, "Pretest Rate 1") Or InStr(sName, "Pretest Volume 1") Or InStr(sName, "Pretest Duration 1") Or InStr(sName, "Pretest Rate 2") Or InStr(sName, "Pretest Volume 2") Or InStr(sName, "Pretest Duration 2") Or InStr(sName, "Repeat Formation EMW 1") Or InStr(sName, "Repeat Formation EMW 2") Or InStr(sName, "Repeat Formation Pressure 1") Or InStr(sName, "Repeat Formation Pressure 2") Or InStr(sName, "Annular Pressure Before") Or InStr(sName, "Annular Pressure After") Or InStr(sName, "Initial Draw Down Pressure") Or InStr(sName, "Repeat Draw Down Pressure 1") Or InStr(sName, "Repeat Draw Down Pressure 2") Or InStr(sName, "6 Sec Slope") Or InStr(sName, "Probe Orientation") Or InStr(sName, "Circulation Rate") Or InStr(sName, "Total Test Time") Or InStr(sName, "Time Since Drilled") Or InStr(sName, "Mud Weight") Or InStr(sName, "Final Temperature") Or sName = "Pump Status" _
                        Or sName = "Quality Bit Best Test" Or sName = "Number Best Test" Or sName = "Test Type Remark" Or sName = "Result Remark" Then
                        sViewName = "(*) " & sName
                    'For Field Other
                    ElseIf sName = "Comments" Or sName = "Pretest Number" Or sName = "Set Time" Or InStr(sName, "Pretest Depth") Or sName = "Formation" Or InStr(sName, "Initial Shut In Press") Or InStr(sName, "Initial Formation EMW") Or InStr(sName, "Final Shut In Press.") Or InStr(sName, "Mobility") Then
                        sViewName = "(+) " & sName
                    Else
                        sViewName = sName
                    End If
                    'lstColumns.AddItem sName
                    lstColumns.AddItem sViewName
                    lstColumns.ItemData(lstColumns.NewIndex) = i
                ElseIf Not .Columns(i).Visible Then
                    'For Field LWD
                    If InStr(sName, "Well Deviation") Or sName = "Test Type" Or InStr(sName, "Pretest Rate 1") Or InStr(sName, "Pretest Volume 1") Or InStr(sName, "Pretest Duration 1") Or InStr(sName, "Pretest Rate 2") Or InStr(sName, "Pretest Volume 2") Or InStr(sName, "Pretest Duration 2") Or InStr(sName, "Repeat Formation EMW 1") Or InStr(sName, "Repeat Formation EMW 2") Or InStr(sName, "Repeat Formation Pressure 1") Or InStr(sName, "Repeat Formation Pressure 2") Or InStr(sName, "Annular Pressure Before") Or InStr(sName, "Annular Pressure After") Or InStr(sName, "Initial Draw Down Pressure") Or InStr(sName, "Repeat Draw Down Pressure 1") Or InStr(sName, "Repeat Draw Down Pressure 2") Or InStr(sName, "6 Sec Slope") Or InStr(sName, "Probe Orientation") Or InStr(sName, "Circulation Rate") Or InStr(sName, "Total Test Time") Or InStr(sName, "Time Since Drilled") Or InStr(sName, "Mud Weight") Or InStr(sName, "Final Temperature") Or sName = "Pump Status" _
                        Or sName = "Quality Bit Best Test" Or sName = "Number Best Test" Or sName = "Test Type Remark" Or sName = "Result Remark" Then
                         sViewName = "(*) " & sName
                    'For Field Other
                    ElseIf sName = "Comments" Or sName = "Pretest Number" Or sName = "Set Time" Or InStr(sName, "Pretest Depth") Or sName = "Formation" Or InStr(sName, "Initial Shut In Press") Or InStr(sName, "Initial Formation EMW") Or InStr(sName, "Final Shut In Press.") Or InStr(sName, "Mobility") Then
                        sViewName = "(+) " & sName
                    Else
                        sViewName = sName
                    End If
                    'lstHidden.AddItem sName
                    lstHidden.AddItem sViewName
                    lstHidden.ItemData(lstHidden.NewIndex) = i
                End If
            End If
        Next i
    End With
    
    
    
    ' sSQL = "SELECT [tblWLPGrid].* FROM [tblWLPGrid]" _
    '   & " WHERE visible = 0 " _
    '   & " ORDER BY Column_No"
    '
    ' Set dbGridSetup = Workspaces(0).OpenDatabase(sdbpathname)
    ' Set rsGridSetup = dbGridSetup.OpenRecordset(sSQL, dbOpenDynaset)
    
    btnMakeVisible.Enabled = False
    btnHideColumn.Enabled = False
    bInitialising = False
    
    'xCentre Me
  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
    Resume exit_sub
  
End Sub


Private Sub Form_Unload(Cancel As Integer)

' rsGridSetup.Close
' Set rsGridSetup = Nothing
' dbGridSetup.Close
' Set dbGridSetup = Nothing

End Sub


Private Sub lstColumns_Click()
Dim icol, iList As Integer
Dim coli As Object
  
    iList = lstColumns.ListIndex
    icol = lstColumns.ItemData(iList)
    Set coli = frmWLPressureData.dbgPressures.Columns(icol)
    btnHideColumn.Enabled = True
    btnMakeVisible.Enabled = False
    
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".lstColumns_Click"
    Resume exit_sub
    
End Sub


Private Sub lstHidden_Click()
Dim i As Integer
Dim coli As Object
  
    i = lstHidden.ListIndex
    Set coli = frmWLPressureData.dbgPressures.Columns(i)
    btnHideColumn.Enabled = False
    btnMakeVisible.Enabled = True
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".lstHidden_Click"
    Resume exit_sub
End Sub
