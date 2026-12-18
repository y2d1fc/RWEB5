VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmObjectProperties 
   Caption         =   "Report Object Properties"
   ClientHeight    =   8100
   ClientLeft      =   2775
   ClientTop       =   3765
   ClientWidth     =   6030
   Icon            =   "frmObjectProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   6030
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnAddComponent 
      Caption         =   "Add Component"
      Height          =   375
      Left            =   1440
      TabIndex        =   11
      Top             =   4260
      Width           =   1425
   End
   Begin VB.CommandButton btnAddLayer 
      Caption         =   "Add Layer"
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Top             =   4260
      Width           =   1215
   End
   Begin VB.CheckBox chkShowHeading 
      Alignment       =   1  'Right Justify
      Caption         =   "Show Heading"
      Height          =   195
      Left            =   90
      TabIndex        =   9
      Top             =   510
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Height          =   3255
      Left            =   120
      ScaleHeight     =   3195
      ScaleWidth      =   5745
      TabIndex        =   8
      Top             =   4740
      Width           =   5805
   End
   Begin TrueOleDBGrid60.TDBGrid TDBGrid1 
      Height          =   2325
      Index           =   0
      Left            =   360
      OleObjectBlob   =   "frmObjectProperties.frx":000C
      TabIndex        =   5
      Top             =   1590
      Visible         =   0   'False
      Width           =   5235
   End
   Begin MSComctlLib.TabStrip tabLayers 
      Height          =   2925
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   5159
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   13
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab10 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab11 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab12 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab13 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtWidthPct 
      Height          =   315
      Left            =   1590
      TabIndex        =   3
      Top             =   780
      Width           =   675
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   6
      Top             =   4260
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4710
      TabIndex        =   7
      Top             =   4260
      Width           =   1215
   End
   Begin VB.TextBox txtHeadingCaption 
      Height          =   315
      Left            =   1590
      TabIndex        =   1
      Top             =   120
      Width           =   4035
   End
   Begin VB.Label Label1 
      Caption         =   "Width Percentage"
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   1365
   End
   Begin VB.Label Label2 
      Caption         =   "Heading Caption"
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   180
      Width           =   1245
   End
End
Attribute VB_Name = "frmObjectProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bOK As Boolean
Private sHeadingCaption As String
Private lWidthPct As Long
Private bShowHeading As Boolean

Dim oComps() As XArrayDBObject.XArrayDB
Dim sReportObjKey As String
Dim oRepObj As CReportObject

Private Sub btnAddComponent_Click()
Dim lLayer As Long
Dim oComponent As CComponent
Dim lComponent As Long
Dim sComponentKey As String
Dim sComponentName As String
Dim oComponentProp As frmComponent

   If Not (tabLayers.SelectedItem Is Nothing) Then
      lLayer = tabLayers.SelectedItem.Index
      lComponent = oRepObj.CLayers(lLayer).CComponents.Count + 1
      
      Set oComponentProp = New frmComponent
      oComponentProp.Show vbModal, Me
      If oComponentProp.DialogResultOK Then
         If oComponentProp.optText.Value = True Then
            sComponentKey = "{text}" + CreateGUID
            sComponentName = "{text}" + oComponentProp.txtText.Text
         ElseIf oComponentProp.optWellName.Value = True Then
            sComponentKey = "{WellName}" + CreateGUID
            sComponentName = "{WellName}"
         ElseIf oComponentProp.optRigName.Value = True Then
            sComponentKey = "{RigName}" + CreateGUID
            sComponentName = "{RigName}"
         ElseIf oComponentProp.optRigRT.Value = True Then
            sComponentKey = "{RigRT}" + CreateGUID
            sComponentName = "{RigRT}"
         ElseIf oComponentProp.optWaterDepth.Value = True Then
            sComponentKey = "{WaterDepth}" + CreateGUID
            sComponentName = "{WaterDepth}"
         ElseIf oComponentProp.optDGRDate.Value = True Then
            sComponentKey = "{DGRDate}" + CreateGUID
            sComponentName = "{DGRDate}"
         ElseIf oComponentProp.optDGRPeriod.Value = True Then
            sComponentKey = "{DGRPeriod}" + CreateGUID
            sComponentName = "{DGRPeriod}"
         Else
         End If
            
         If sComponentKey <> "" Then
            Set oComponent = oRepObj.CLayers(lLayer).CComponents.Add(sComponentName, 10, sComponentKey)
         Else
            Set oComponent = oRepObj.CLayers(lLayer).CComponents.Add("Component" + Format$(lComponent, "00"), 10, "Component" + Format$(lComponent, "00"))
         End If
         
         oComps(lLayer).ReDim 1, lComponent, 1, 2
         oComps(lLayer)(lComponent, 1) = oComponent.ComponentName
         oComps(lLayer)(lComponent, 2) = oComponent.WidthPct
         TDBGrid1(lLayer).ReBind
      End If
   End If
End Sub

Private Sub btnAddLayer_Click()
Dim lLayer As Long
Dim sLayerName As String

   sLayerName = "Lyr" + Format$(oRepObj.CLayers.Count + 1, "00")
   tabLayers.Tabs.Add , , sLayerName
   oRepObj.CLayers.Add sLayerName
   lLayer = oRepObj.CLayers.Count
   ReDim Preserve oComps(lLayer)
         
   Load TDBGrid1(lLayer)
   TDBGrid1(lLayer).Visible = True
   TDBGrid1(lLayer).Enabled = True
   ReDim Preserve oComps(lLayer)
   Set oComps(lLayer) = New XArrayDB
   oComps(lLayer).ReDim 1, oRepObj.CLayers(lLayer).CComponents.Count, 1, 2
   TDBGrid1(lLayer).Array = oComps(lLayer)
   TDBGrid1(lLayer).ReBind

   SizeTabChildren lLayer
   
   'tabLayers.SelectedItem.Index = lLayer
   tabLayers.Tabs(lLayer).Selected = True
   'tabLayers_Click
End Sub

Private Sub SizeTabChildren(ByVal nTab As Integer)
   TDBGrid1(nTab).Left = tabLayers.ClientLeft
   TDBGrid1(nTab).Top = tabLayers.ClientTop + (Screen.TwipsPerPixelY * 2)
   TDBGrid1(nTab).Width = tabLayers.ClientWidth
   TDBGrid1(nTab).Height = tabLayers.ClientHeight - (Screen.TwipsPerPixelY * 2)
End Sub

Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub


Private Sub Form_Load()
   txtHeadingCaption.Text = sHeadingCaption
   bOK = False
End Sub


Private Sub Form_Resize()
Dim iVar As Integer

   tabLayers.Width = Me.ScaleWidth - (tabLayers.Left * 2)
   Picture1.Width = Me.ScaleWidth - (Picture1.Left * 2)
   
   For iVar = 1 To oRepObj.CLayers.Count
      SizeTabChildren iVar
   Next
   
End Sub

Private Sub OKButton_Click()
Dim lvar As Long
Dim lLayer As Long
Dim nLayers As Long
Dim nComponents As Long

   OKButton.SetFocus
   DoEvents
   
   sHeadingCaption = txtHeadingCaption.Text
   If IsNumeric(txtWidthPct.Text) Then
      lWidthPct = Val(txtWidthPct.Text)
   End If
   bShowHeading = (chkShowHeading.Value = vbChecked)
   
   oRepObj.HeadingCaption = sHeadingCaption
   oRepObj.WidthPct = lWidthPct
   oRepObj.ShowHeading = bShowHeading
   
   nLayers = oRepObj.CLayers.Count
   For lLayer = 1 To nLayers
      nComponents = oRepObj.CLayers(lLayer).CComponents.Count
      For lvar = 1 To nComponents
         oRepObj.CLayers(lLayer).CComponents(lvar).WidthPct = oComps(lLayer)(lvar, 2)
      Next lvar
   Next lLayer
   
   bOK = True
   Unload Me
End Sub


Public Property Get ReturnOK() As Boolean
   ReturnOK = bOK
End Property
Public Property Let ReturnOK(ByVal vNewValue As Boolean)
   bOK = vNewValue
End Property


Public Property Get HeadingCaption() As String
   HeadingCaption = sHeadingCaption
End Property
Public Property Let HeadingCaption(ByVal vNewValue As String)
   sHeadingCaption = vNewValue
End Property


Public Property Get WidthPct() As Long
   WidthPct = lWidthPct
End Property
Public Property Let WidthPct(ByVal vNewValue As Long)
   lWidthPct = vNewValue
End Property


Public Property Get ShowHeading() As Boolean
   ShowHeading = bShowHeading
End Property
Public Property Let ShowHeading(ByVal vNewValue As Boolean)
   bShowHeading = vNewValue
End Property


Public Sub LoadReportObject(oReportObj As CReportObject)
Dim nComponents As Long
Dim oComponent As CComponent
Dim lRow As Long
Dim oLayer As PDSIReport.CLayer
Dim lLayer As Long

   Set oRepObj = oReportObj
   
   sReportObjKey = oReportObj.Key
   
   Do While tabLayers.Tabs.Count > 0
      tabLayers.Tabs.Remove 1
   Loop
   lLayer = 0
   
   sHeadingCaption = oReportObj.HeadingCaption
   txtHeadingCaption.Text = sHeadingCaption
   lWidthPct = oReportObj.WidthPct
   txtWidthPct.Text = CStr(lWidthPct)
   bShowHeading = oReportObj.ShowHeading
   If bShowHeading Then
      chkShowHeading.Value = vbChecked
   Else
      chkShowHeading.Value = vbUnchecked
   End If
   
   For Each oLayer In oReportObj.CLayers
      tabLayers.Tabs.Add , , oLayer.LayerName
      lLayer = lLayer + 1
      'tabLayers.Tabs(1).Caption = oLayer.LayerName 'oReportObj.CLayers(1).LayerName
         
      ReDim Preserve oComps(lLayer)
      Set oComps(lLayer) = New XArrayDB
      oComps(lLayer).ReDim 1, oLayer.CComponents.Count, 1, 2 'oReportObj.CLayers(1).CComponents.Count, 1, 2
      
      lRow = 0
      For Each oComponent In oLayer.CComponents 'oReportObj.CLayers(1).CComponents
         lRow = lRow + 1
         oComps(lLayer)(lRow, 1) = oComponent.ComponentName
         oComps(lLayer)(lRow, 2) = oComponent.WidthPct
      Next
      
      Load TDBGrid1(lLayer)
      TDBGrid1(lLayer).Visible = True
      TDBGrid1(lLayer).Enabled = True
      TDBGrid1(lLayer).Array = oComps(lLayer)
      TDBGrid1(lLayer).ReBind
   Next
   
   For lLayer = 1 To oReportObj.CLayers.Count
      TDBGrid1(lLayer).Top = tabLayers.ClientTop + (Screen.TwipsPerPixelY * 4)
      TDBGrid1(lLayer).Height = tabLayers.ClientHeight - (Screen.TwipsPerPixelY * 6)
      TDBGrid1(lLayer).Left = tabLayers.ClientLeft + (Screen.TwipsPerPixelX * 4)
      TDBGrid1(lLayer).Width = tabLayers.ClientWidth - (Screen.TwipsPerPixelX * 8)
   Next
   
   On Error Resume Next
   tabLayers.Tabs(1).Selected = True
   TDBGrid1(1).ZOrder
   
   DrawLayout
End Sub


Private Sub DrawLayout()
Dim nComponents As Long
Dim oComponent As PDSIReport.CComponent
Dim lRow As Long
Dim oLayer As PDSIReport.CLayer
Dim lLayer As Long
Dim nLayers As Long
Dim xOffset As Single
Dim yOffset As Single
Dim xWidth As Single
Dim yHeight As Single
Dim lComponent As Long
Dim picLeft As Single, picTop As Single, picHeight As Single, picWidth As Single

Dim nLayerUnits As Long

   Picture1.Cls
   
   nLayers = oRepObj.CLayers.Count
   lLayer = 0
   
   Picture1.FillColor = vbWhite
   Picture1.FillStyle = vbFSSolid
   
   picLeft = Picture1.ScaleLeft
   picTop = Picture1.ScaleLeft
   picHeight = Picture1.ScaleHeight - Screen.TwipsPerPixelY
   picWidth = Picture1.ScaleWidth - Screen.TwipsPerPixelX
   
   nLayerUnits = 0
   For Each oLayer In oRepObj.CLayers
      nLayerUnits = nLayerUnits + oLayer.DesignHeight
   Next
   
'   For Each oLayer In oRepObj.CLayers
'      lLayer = lLayer + 1
'
'      If tabLayers.SelectedItem.Caption = oLayer.LayerName Then
'         Picture1.FillColor = vbYellow
'      Else
'         Picture1.FillColor = vbWhite
'      End If
'
'      xOffset = picLeft
'      yOffset = picTop + (picHeight / nLayers) * (lLayer - 1)
'      yHeight = picHeight / nLayers
'
'      For Each oComponent In oLayer.CComponents
'         xWidth = picWidth * (oComponent.WidthPct / 100)
'         Picture1.Line (xOffset, yOffset)-(xOffset + xWidth, yOffset + yHeight), vbBlack, B
'
'         xOffset = xOffset + xWidth
'      Next
'   Next

   nLayers = UBound(oComps)
   
   yOffset = 0
   yHeight = 0
   
   For lLayer = 1 To nLayers
      
      If tabLayers.SelectedItem.Caption = oRepObj.CLayers(lLayer).LayerName Then
         Picture1.FillColor = &HC0FFFF   '&H00C0FFFF&'vbYellow
      Else
         Picture1.FillColor = vbWhite
      End If
      
      xOffset = picLeft
      yOffset = yOffset + yHeight '(picHeight / nLayers) * (lLayer - 1)
      'yHeight = picHeight / nLayers
      yHeight = picHeight / nLayerUnits * oRepObj.CLayers(lLayer).DesignHeight
      
      nComponents = oComps(lLayer).UpperBound(1)
      For lComponent = 1 To nComponents
         xWidth = picWidth * (oComps(lLayer)(lComponent, 2) / 100)
         Picture1.Line (xOffset, yOffset)-(xOffset + xWidth, yOffset + yHeight), vbBlack, B
         
         xOffset = xOffset + xWidth
      Next
   Next

End Sub


Private Sub tabLayers_Click()
   TDBGrid1(tabLayers.SelectedItem.Index).ZOrder
   DrawLayout
End Sub


Private Sub TDBGrid1_AfterColEdit(Index As Integer, ByVal ColIndex As Integer)
Dim lvar As Long
   If IsNumeric(TDBGrid1(Index).Columns(ColIndex).Value) Then
      lvar = TDBGrid1(Index).Columns(ColIndex).Value
      'If lvar < 5 Then
      If lvar = 0 And (Left$(sReportObjKey, 7) = "Custom_") Then
         'no problem for custom component
      Else
         If lvar < 4 Then
            TDBGrid1(Index).Columns(ColIndex).Value = 4 '5
         End If
      End If
   Else
      On Error Resume Next
      lvar = Val(CStr(TDBGrid1(Index).Columns(ColIndex).Value))
      If Err.Number <> 0 Then
         If (Left$(sReportObjKey, 7) = "Custom_") Then
            lvar = 0
         Else
            lvar = 4
         End If
      End If
      'If lvar < 5 Then
      If lvar = 0 And (Left$(sReportObjKey, 7) = "Custom_") Then
         'no problem for custom component
      Else
         If lvar < 4 Then
            lvar = 4 '5
         End If
      End If
      TDBGrid1(Index).Columns(ColIndex).Value = lvar
   
   End If
End Sub

Private Sub TDBGrid1_FetchCellStyle(Index As Integer, ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
'MsgBox ""
   If Col = 0 Then
      CellStyle.BackColor = vb3DFace
   End If
End Sub


Private Sub TDBGrid1_FormatText(Index As Integer, ByVal ColIndex As Integer, Value As Variant, Bookmark As Variant)
'MsgBox ""
Dim lvar As Long

   If IsNumeric(Value) Then
      If Value < 5 Then Value = 5
      Value = Format(Value, "0")
      'TDBGrid1(Index).Columns(ColIndex).CellText(Bookmark) = Value
      'TDBGrid1(Index).Bookmark = Bookmark
      'TDBGrid1(Index).Columns(ColIndex).Value = Value
   Else
      On Error Resume Next
      Value = Val(CStr(Value))
      If Err.Number <> 0 Then
         Value = 5
      End If
      Value = Format(Value, "0")
      'TDBGrid1(Index).Bookmark = Bookmark
      'TDBGrid1(Index).Columns(ColIndex).Value = Value
      'TDBGrid1(Index).Columns(ColIndex).CellValue(Bookmark) = Value
      
   End If
End Sub


Private Sub TDBGrid1_LostFocus(Index As Integer)
   If TDBGrid1(Index).DataChanged Then
      TDBGrid1(Index).Update
   End If
End Sub


Private Sub TDBGrid1_RowColChange(Index As Integer, LastRow As Variant, ByVal LastCol As Integer)
'TDBGrid1(Index).Update
   'If TDBGrid1(Index).DataChanged Then
      'TDBGrid1(Index).Update
      DrawLayout

   'End If

End Sub

Private Sub TDBGrid1_Validate(Index As Integer, Cancel As Boolean)
'MsgBox ""
End Sub
