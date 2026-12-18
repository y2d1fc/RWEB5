VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.3#0"; "PDSIGraphing.ocx"
Begin VB.Form frmGraph 
   ClientHeight    =   6000
   ClientLeft      =   2280
   ClientTop       =   4815
   ClientWidth     =   10935
   HelpContextID   =   4
   Icon            =   "frmGraph.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   10935
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picPaste 
      Height          =   495
      Left            =   7260
      ScaleHeight     =   435
      ScaleWidth      =   405
      TabIndex        =   3
      Top             =   4050
      Visible         =   0   'False
      Width           =   465
   End
   Begin MSComctlLib.StatusBar stbMain 
      Align           =   2  'Align Bottom
      Height          =   345
      Left            =   0
      TabIndex        =   2
      Top             =   5655
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   609
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
      EndProperty
   End
   Begin MSComctlLib.Toolbar tlbMain 
      Align           =   1  'Align Top
      Height          =   330
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Style           =   1
      ImageList       =   "imlMain"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   15
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Properties"
            Object.ToolTipText     =   "Chart Options"
            ImageKey        =   "Properties"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Save"
            Object.ToolTipText     =   "Save Settings to Template"
            ImageKey        =   "Save"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "SaveAs"
            Object.ToolTipText     =   "Save Settings to New Template"
            ImageKey        =   "SaveAs"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "ZoomIn"
            Object.ToolTipText     =   "Zoom In"
            ImageKey        =   "ZoomIn"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "ZoomOut"
            Object.ToolTipText     =   "Restore View"
            ImageKey        =   "ZoomOut"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Line"
            Object.ToolTipText     =   "Gradient Tool"
            ImageKey        =   "Gradien"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "SelectSeries"
            Object.ToolTipText     =   "Select/Unselect Series. Use <Alt> to remove."
            ImageKey        =   "Selection"
            Style           =   1
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Regression"
            Object.ToolTipText     =   "Regression through selection points"
            ImageKey        =   "Regression"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Text"
            Object.ToolTipText     =   "Text Tool"
            ImageKey        =   "Text"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "HorizontalLine"
            Object.ToolTipText     =   "Horizontal Line Tool"
            ImageKey        =   "HorizontalLine"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy to Clipboard"
            ImageKey        =   "Copy"
         EndProperty
      EndProperty
   End
   Begin PDSIGraphing.PDSIGraph grpMain 
      Height          =   4185
      Left            =   60
      TabIndex        =   0
      Top             =   630
      Width           =   6945
      _ExtentX        =   12250
      _ExtentY        =   7382
      Appearance      =   0
      BorderStyle     =   0
   End
   Begin MSComctlLib.ImageList imlMain 
      Left            =   7170
      Top             =   2400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":0442
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":0794
            Key             =   "Properties"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":0AE6
            Key             =   "Text"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":0E38
            Key             =   "ZoomIn"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":118A
            Key             =   "ZoomOut"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":14DC
            Key             =   "Save"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":182E
            Key             =   "SaveAs"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":1B80
            Key             =   "Line"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":1ED2
            Key             =   "Regression"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":2224
            Key             =   "Selection"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":2576
            Key             =   "HorizontalLine"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmGraph.frx":28C8
            Key             =   "Gradien"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Form           : frmGraph
'Abstract       : Display graph from selected template
'Author         : Dany Irawan
'Created        : November 15, 2005
'Dependency     : PDSIGraphing.ocx, Common Controls 6.0
'Modifications  :


Option Explicit

Private Const TOOLBAR_KEY_PROPERTIES = "Properties"
Private Const TOOLBAR_KEY_SAVE As String = "Save"
Private Const TOOLBAR_KEY_SAVE_AS As String = "SaveAs"
Private Const TOOLBAR_KEY_ZOOM_IN = "ZoomIn"
Private Const TOOLBAR_KEY_ZOOM_OUT = "ZoomOut"
Private Const TOOLBAR_KEY_TEXT = "Text"
Private Const TOOLBAR_KEY_LINE = "Line"
Private Const TOOLBAR_KEY_COPY = "Copy"
Private Const TOOLBAR_KEY_SELECT_SERIES = "SelectSeries"
Private Const TOOLBAR_KEY_REGRESSION = "Regression"
Private Const TOOLBAR_KEY_HORIZONTAL_LINE = "HorizontalLine"

Private Const COLOR_MINOR_AXIS As Long = &HFFC0C0 '&HD2BDB6

Private mvarYAxisMin As Double
Private mvarYAxisMax As Double
Private mvarYAxisUnit As Double
Private mvarYAxisMinorUnit As Double
Private mvarXAxisMin As Double
Private mvarXAxisMax As Double
Private mvarXAxisUnit As Double
Private mvarXAxisMinorUnit As Double
Private blnIsOriginalScaleSaved As Boolean
'

Private objTemplateManager As TemplateManagerInterface
Private objTemplate As Template
Private objView As View
Private objDialogForm As frmDlgOpenSave
Private objCaller As frmMain
'

Public Sub Init(ByRef TemplateManager As TemplateManagerInterface, ByRef Template As Template, ByRef View As View, ByRef DialogForm As frmDlgOpenSave, ByRef Caller As frmMain)
    
    blnIsOriginalScaleSaved = False
    grpMain.ClearGraphPicture
    ClearLineObjects
    ClearTextObjects
    ClearLines
    ClearSeries
    ClearTrends
    ClearSelectedPoints
    grpMain.Refresh
    grpMain.AllowConfiguration = True
    grpMain.GraphLegend.Visible = True
    Set objTemplateManager = TemplateManager
    Set objTemplate = Template
    Set objView = View
    Set objDialogForm = DialogForm
    Set objCaller = Caller
    
End Sub

Private Sub ClearLineObjects()
    
    While grpMain.LineObjects.Count > 0
        grpMain.LineObjects.Remove 1
    Wend
    
End Sub

Private Sub ClearTextObjects()
    
    While grpMain.TextObjects.Count > 0
        grpMain.TextObjects.Remove 1
    Wend
    
End Sub

Private Sub ClearLines()
    
    While grpMain.Lines.Count > 0
        grpMain.Lines.Remove 1
    Wend
    
End Sub

Private Sub ClearSeries()
    
    While grpMain.Series.Count > 0
        grpMain.Series.Remove 1
    Wend
    
End Sub

Private Sub ClearTrends()
    
    While grpMain.Trends.Count > 0
        grpMain.Trends.Remove 1
    Wend
    
End Sub

Private Sub ClearSelectedPoints()
    
    While grpMain.SelectedPointsSeries.SeriesPoints.Count > 0
        grpMain.SelectedPointsSeries.SeriesPoints.Remove 1
    Wend
    
End Sub

Public Sub ClearSeriesPoints()
    
    Dim i As Integer
    With grpMain
        .ClearGraphPicture
        For i = 1 To .Series.Count
            While .Series(i).SeriesPoints.Count > 0
                .Series(i).SeriesPoints.Remove 1
            Wend
        Next i
    End With
    
End Sub

Public Sub SetUnitAxis(ByVal MaxX As Double, ByVal MinX As Double, ByVal MaxY As Double, ByVal MinY As Double)
    
    With grpMain
        .XAxis.MinorUnit = GetUnit(MinX, MaxX)
        .XAxis.Unit = .XAxis.MinorUnit * 5
        .XAxis.MinorAxisColor = COLOR_MINOR_AXIS
        .XAxis.ShowMinorGridlines = True
        .XAxis.MinorAxisLineStyle = vbSolid
        .YAxis.MinorUnit = GetUnit(MinY, MaxY)
        .YAxis.Unit = .YAxis.MinorUnit * 5
        .YAxis.ShowMinorGridlines = True
        .YAxis.MinorAxisColor = COLOR_MINOR_AXIS
        .YAxis.MinorAxisLineStyle = vbSolid
        
'        .XAxis.Min = ((MinX - .XAxis.Unit) \ 50) * 50
'        .XAxis.Max = ((MaxX + .XAxis.Unit) \ 50 + 1) * 50
'        .YAxis.Min = ((MinY - .YAxis.Unit) \ 50) * 50
'        .YAxis.Max = ((MaxY + .YAxis.Unit) \ 50 + 1) * 50
        
        .XAxis.Min = (MinX \ 50) * 50
        .XAxis.Max = (MaxX \ 50 + 1) * 50
        .YAxis.Min = (MinY \ 50) * 50
        .YAxis.Max = (MaxY \ 50 + 1) * 50
        .YAxis.Reverse = True
    End With
    
End Sub

Private Function GetUnit(ByVal Min As Double, ByVal Max As Double) As Long
    
    If (Max - Min) > 100000000 Then
        GetUnit = 10000000
    ElseIf (Max - Min) > 10000000 Then
        GetUnit = 1000000
    ElseIf (Max - Min) > 1000000 Then
        GetUnit = 100000
    ElseIf (Max - Min) > 100000 Then
        GetUnit = 10000
    ElseIf (Max - Min) > 10000 Then
        GetUnit = 1000
    ElseIf (Max - Min) > 1000 Then
        GetUnit = 100
    Else
        GetUnit = 10
    End If
    
End Function

Private Sub Form_Load()
    
    ManageSaveButtons
    
End Sub

Private Sub Form_Resize()

    If WindowState = vbMinimized Then
        Exit Sub
    End If
    grpMain.Move grpMain.Left, tlbMain.Height, ScaleWidth, ScaleHeight - tlbMain.Height - stbMain.Height
    
End Sub

Private Sub Form_Unload(Cancel As Integer)

    Cancel = 1
    Hide
    
End Sub

'Abstract   : Save original scale when the graph first shown, and change the scale according to zoom selection
Private Sub grpMain_ZoomScaleChanged()
    
    If Not blnIsOriginalScaleSaved Then
        SaveOriginalScale
        blnIsOriginalScaleSaved = True
    End If
    With grpMain
        .XAxis.Min = .ZoomXAxis.Min
        .XAxis.Max = .ZoomXAxis.Max
        .XAxis.Unit = .ZoomXAxis.Unit
        .XAxis.MinorUnit = .ZoomXAxis.MinorUnit
        
        .YAxis.Min = .ZoomYAxis.Min
        .YAxis.Max = .ZoomYAxis.Max
        .YAxis.Unit = .ZoomYAxis.Unit
        .YAxis.MinorUnit = .ZoomYAxis.MinorUnit
    End With
    
End Sub

Private Sub SaveOriginalScale()
    
    With grpMain
        mvarYAxisMin = .YAxis.Min
        mvarYAxisMax = .YAxis.Max
        mvarYAxisUnit = .YAxis.Unit
        mvarYAxisMinorUnit = .YAxis.MinorUnit
        mvarXAxisMin = .XAxis.Min
        mvarXAxisMax = .XAxis.Max
        mvarXAxisUnit = .XAxis.Unit
        mvarXAxisMinorUnit = .XAxis.MinorUnit
    End With
    
End Sub

Private Sub tlbMain_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    If Button.Key <> TOOLBAR_KEY_SELECT_SERIES Then
        grpMain.ClearTools
        tlbMain.Buttons(TOOLBAR_KEY_SELECT_SERIES).Value = tbrUnpressed
    End If
    
    Select Case Button.Key
        Case TOOLBAR_KEY_PROPERTIES
            grpMain.ShowOptions
        Case TOOLBAR_KEY_SAVE
            Save
        Case TOOLBAR_KEY_SAVE_AS
            SaveAs
        Case TOOLBAR_KEY_ZOOM_IN
            grpMain.SelectZoomTool
        Case TOOLBAR_KEY_ZOOM_OUT
            RestoreView
        Case TOOLBAR_KEY_COPY
            CopyGraph
        Case TOOLBAR_KEY_TEXT
            grpMain.SelectTextTool
        Case TOOLBAR_KEY_LINE
            grpMain.SelectGradientTool
        Case TOOLBAR_KEY_SELECT_SERIES
            If Button.Value = tbrPressed Then
                grpMain.SelectSeriesSelectionTool
            Else
                grpMain.ClearTools
            End If
        Case TOOLBAR_KEY_REGRESSION
            grpMain.SelectedPointRegression
            grpMain.AllowSync = False
        Case TOOLBAR_KEY_HORIZONTAL_LINE
            grpMain.SelectLineTool_Horizontal
    End Select
        
End Sub

Private Sub Save()
    
    If objTemplate.IsInternal Then
        
        Dim objSelectedTemplate As Template, blnIsOverWrite As Boolean, blnIsCancel As Boolean
        GetInfoFromDialog blnIsCancel, blnIsOverWrite, objSelectedTemplate
        
        If blnIsCancel Then
            Exit Sub
        End If
        
        With objTemplate
            .TemplateID = objSelectedTemplate.TemplateID
            .CreatedDate = Now
            .CreatedBy = gstrUserID
            .CustomName = objSelectedTemplate.CustomName
            .GroupID = objSelectedTemplate.GroupID
            .IsInternal = False
            .IsPrivate = objSelectedTemplate.IsPrivate
        End With
    End If
    
    With objTemplate
        .ModifiedBy = gstrUserID
        .ModifiedDate = Now
    End With
    
    MousePointer = vbHourglass
    objTemplateManager.SaveView objView, objTemplate
    
    objCaller.FormMode = FormModeOpen
    objCaller.SetFormCaption
    Caption = objCaller.Caption & " Graph"
    
    MousePointer = vbDefault
            
End Sub

Private Sub SaveAs()
    
    On Error GoTo ErrorHandler
    
    Dim objSelectedTemplate As Template, blnIsOverWrite As Boolean, blnIsCancel As Boolean
    GetInfoFromDialog blnIsCancel, blnIsOverWrite, objSelectedTemplate
    
    If blnIsCancel Then
        Exit Sub
    End If
            
    Dim strCurrentName As String, strCurrentGroup As String
    Dim strCurrentID As String
    
    With objTemplate
        strCurrentID = .TemplateID
        strCurrentName = .CustomName
        strCurrentGroup = .GroupID
                
        .TemplateID = objSelectedTemplate.TemplateID
        .CustomName = objSelectedTemplate.CustomName
        .GroupID = objSelectedTemplate.GroupID
        .IsInternal = False
        .ModifiedBy = gstrUserID
        .ModifiedDate = Now
        .IsPrivate = objSelectedTemplate.IsPrivate
    End With
            
    MousePointer = vbHourglass
    objTemplateManager.SaveView objView, objTemplate
    
    objCaller.FormMode = FormModeOpen
    objCaller.SetFormCaption
    Caption = objCaller.Caption & " Graph"
    
    MousePointer = vbDefault
        
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    With objTemplate
        .TemplateID = strCurrentID
        .CustomName = strCurrentName
        .GroupID = strCurrentGroup
    End With
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub GetInfoFromDialog(ByRef IsCancel As Boolean, ByRef IsOverWrite As Boolean, ByRef Template As Template)
    
    With objDialogForm
        
        .DialogMode = DialogSave
        If objTemplate.IsInternal Then
            .SelectedGroupID = ""
        Else
            If Not objTemplate.IsInternal Then
                .SelectedGroupID = objTemplate.GroupID
            Else
                .SelectedGroupID = ""
            End If
        End If
        .Show vbModal, Me
        
        IsCancel = .IsCancel
        IsOverWrite = .IsOverWrite
        Set Template = .Template
                
    End With
            
End Sub

'Abstract   : A workaround to put graphing data to clipboard using code (an alternative to context menu)
Private Sub CopyGraph()
    
    Set picPaste.Picture = LoadPicture("")
    Set picPaste.Picture = grpMain.GraphPicture
    grpMain.ClearGraphPicture
    grpMain.Refresh
    Clipboard.Clear
    Clipboard.SetData picPaste.Picture, vbCFBitmap
    Set picPaste.Picture = LoadPicture("")
   
End Sub

'Abstract   : Restore scale to the original scale when the graph first shown
Private Sub RestoreView()
    
    If blnIsOriginalScaleSaved Then
        With grpMain
            .YAxis.Min = mvarYAxisMin
            .YAxis.Max = mvarYAxisMax
            .YAxis.Unit = mvarYAxisUnit
            .YAxis.MinorUnit = mvarYAxisMinorUnit
            .XAxis.Min = mvarXAxisMin
            .XAxis.Max = mvarXAxisMax
            .XAxis.Unit = mvarXAxisUnit
            .XAxis.MinorUnit = mvarXAxisMinorUnit
            .Refresh
        End With
    End If
    
End Sub

Private Sub ManageSaveButtons()
    
    If gblnIsReadOnly Then
        DisableSaveButtons
    End If
    
End Sub
Private Sub DisableSaveButtons()
    
    tlbMain.Buttons(TOOLBAR_KEY_SAVE).Enabled = False
    tlbMain.Buttons(TOOLBAR_KEY_SAVE_AS).Enabled = False
    
End Sub
