VERSION 5.00
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.5#0"; "PDSIGR~1.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmPlatformLayout 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Slot Layout"
   ClientHeight    =   9510
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9090
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   14
   Icon            =   "frmPlatformLayout.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9510
   ScaleWidth      =   9090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ImageList imgTool 
      Left            =   4170
      Top             =   3450
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   15
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformLayout.frx":000C
            Key             =   "imgZoomIn"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformLayout.frx":011E
            Key             =   "imgPrint"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformLayout.frx":0660
            Key             =   "imgZoomOut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformLayout.frx":0772
            Key             =   "imgTextObj"
         EndProperty
      EndProperty
   End
   Begin PDSIGraphing.PDSIGraph graSlots 
      Height          =   8505
      Left            =   0
      TabIndex        =   1
      Top             =   435
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   15002
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   7770
      TabIndex        =   0
      Top             =   9060
      Width           =   1215
   End
   Begin MSComctlLib.Toolbar tbrSpider 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9090
      _ExtentX        =   16034
      _ExtentY        =   1058
      ButtonWidth     =   609
      ButtonHeight    =   556
      ImageList       =   "imgTool"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnZoomIn"
            Object.ToolTipText     =   "Zoom In"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnZoomOut"
            Object.ToolTipText     =   "Zoom Out"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "btnTextObj"
            Object.ToolTipText     =   "Add Text Object"
            ImageIndex      =   4
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmPlatformLayout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 14
Option Explicit
'Modification
'
'ER-20140923-1. To Change mouse pointer to hourglass (busy)
'ER-20140923-2. Chart Property menu should enabled at Form Slot Layout , just like Spider Plot
'ER-20140923-3. To Change mouse pointer back to default
'ER-20140923-4. To Change mouse pointer back to default
'ER-20140923-5. Chart at Slot Layout should be able to zoom in , zoom out, and add textbox , just like chart at Spider Plot
'ER-20140923-6. Chart at Slot Layout should be able to zoom out, just like chart at Spider Plot
'ER-20140923-7. Chart at Slot Layout should be able to zoom in, just like chart at Spider Plot

#If False Then
   Dim fields
   Dim value
#End If

Public sPlatformID As String
Public sPlatformName As String

Private Sub cmdClose_Click()
   Unload Me
End Sub


Public Sub InitForm()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim cu As PDSIUOM.UOM
Dim dOffX As Double
Dim dOffY As Double
Dim lSlotNo As Long
Dim sMinX As Double
Dim sMaxX As Double
Dim sMinY As Double
Dim sMaxY As Double

   On Error GoTo err_handler
   
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-1. To Change mouse pointer to hourglass (busy)
'ER-20140923-2. Chart Property menu should enabled at Form Slot Layout , just like Spider Plot
'-------------------------------------------------------------------------------
   Screen.MousePointer = vbHourglass
   graSlots.AllowConfiguration = False 'True
'-------------------------------------------------------------------------------
'  End Add
'-------------------------------------------------------------------------------
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   sSql = "SELECT Slot_ID, Slot_Name, Slot_Number, Offset_X,Offset_Y "
   sSql = sSql & " FROM Platform_Slots "
   sSql = sSql & " WHERE Platform_ID=" & SqlChar(sPlatformID)
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint

   

   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         lSlotNo = rs.fields("Slot_Number").value
         
         'Set oSeries = graSlots.Series.Add("Slot #" & lSlotNo, "")
         Set oSeries = graSlots.Series.Add("Slot #" & CStr(lSlotNo), "")
         
         If SlotInUse(rs.fields("Slot_ID")) Then
            oSeries.SeriesShape = stCircle
            oSeries.SeriesShapeColor = vbGreen
         Else
            oSeries.SeriesShape = stCircle 'stTube
            oSeries.SeriesShapeColor = &HC0C0C0
         End If

         oSeries.SeriesShapeSize = 10
         oSeries.DataLabelHorizontalPos = hPositionRight
         oSeries.DataLabelVerticalPos = vPositionAbove
         
         dOffX = 0
         If Not IsNull(rs.fields("Offset_X").value) Then
            dOffX = cu.getX("Platform_Slots", "Offset_X", rs.fields("Offset_X").value)
         End If
         dOffY = 0
         If Not IsNull(rs.fields("Offset_Y").value) Then
            dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.fields("Offset_Y").value)
         End If
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         
         'AS-20140526
         If bUseSlotReference And lSlotNo = -1 Then
            oSeries.ShowDataLabel = False
         Else
            oSeries.ShowDataLabel = True
         End If
         
         'oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel
         
         
         Set oSeries = graSlots.Series.Add(rs.fields("Slot_Name").value, "")
         'If SlotInUse(rs.Fields("Slot_ID")) Then
         '   oSeries.SeriesShape = stCircle
         '   oSeries.SeriesShapeColor = vbGreen
         'Else
            oSeries.SeriesShape = stTube
            oSeries.SeriesShapeColor = vbBlack
         'End If
         
         oSeries.SeriesShapeSize = 10
               
         'dOffX = cu.getX("Platform_Slots", "Offset_X", rs.Fields("Offset_X").Value)
         'dOffY = cu.getX("Platform_Slots", "Offset_Y", rs.Fields("Offset_Y").Value)
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         
         oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel
         
         
         
         If dOffX < sMinX Then
            sMinX = dOffX
         ElseIf dOffX > sMaxX Then
            sMaxX = dOffX
         End If
         
         If dOffY < sMinY Then
            sMinY = dOffY
         ElseIf dOffY > sMaxY Then
            sMaxY = dOffY
         End If
         
         rs.MoveNext
      Loop
   End If
   
   sMinX = ((sMinX \ 10) - 1) * 10
   sMaxX = ((sMaxX \ 10) + 1) * 10
   sMinY = ((sMinY \ 10) - 1) * 10
   sMaxY = ((sMaxY \ 10) + 1) * 10
   
   graSlots.ChartLabel.Caption = sPlatformName & " Platform"
   graSlots.ChartLabel.Font.Size = 12
   graSlots.ChartLabel.Font.Bold = True
      
   With graSlots.XAxisLabel
      .Caption = "<<< W  (" & cu.Label("Platform_Slots", "Offset_X") & ")  E >>>"
      On Error Resume Next
      '.Font.FontName = "Arial Narrow"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With graSlots.YAxisLabel
      .Caption = "<<< S  (" & cu.Label("Platform_Slots", "Offset_Y") & ")  N >>>"
      On Error Resume Next
      '.Font.FontName = "Arial Narrow"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With graSlots.XAxis
      .min = sMinX
      .Max = sMaxX
      .ShowMinorGridlines = True
      .unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With
   
   
   With graSlots.YAxis
      .min = sMinY
      .Max = sMaxY
      .ShowMinorGridlines = True
      .unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With
   
   graSlots.Refresh
   
exit_sub:
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'ER-20140923-3. To Change mouse pointer back to default
'-------------------------------------------------------------------------------
   Screen.MousePointer = vbDefault
   ReleaseObject cu
   RWEB_Close
   ReleaseObject rs
   Exit Sub
   
err_handler:
'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'ER-20140923-4. To Change mouse pointer back to default
'-------------------------------------------------------------------------------
   Screen.MousePointer = vbDefault
   LogError Err.Number, Err.Description, Me.Name & ".InitForm()"
   Resume exit_sub
Resume
End Sub

Private Sub Form_Load()
   tbrSpider.Appearance = cc3D
   tbrSpider.BorderStyle = ccFixedSingle
   tbrSpider.Style = tbrFlat 'tbrStandard

End Sub

Private Sub Form_Resize()
   'graSlots.Move 0, 0
   graSlots.Move 0, tbrSpider.Height, Me.ScaleWidth, Me.ScaleHeight - tbrSpider.Height - cmdClose.Height - 200 '- cmdClose.Height - (Screen.TwipsPerPixelY * 10)
   cmdClose.Move Me.ScaleWidth - cmdClose.Width - 200, Me.ScaleHeight - cmdClose.Height - 100
End Sub

'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-5. Chart at Slot Layout should be able to zoom in , zoom out, and add textbox , just like chart at Spider Plot
'-------------------------------------------------------------------------------
Private Sub tbrSpider_ButtonClick(ByVal Button As MSComctlLib.Button)
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   DoEvents
   
   If Button.Key = "btnZoomOut" Then
      ZoomOut
   End If

   If Button.Key = "btnZoomIn" Then
      ZoomIn
   End If
   
   If Button.Key = "btnTextObj" Then
      graSlots.SelectTextTool
   End If
   
   bInHere = False
End Sub

'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-6. Chart at Slot Layout should be able to zoom out, just like chart at Spider Plot
'-------------------------------------------------------------------------------
Private Sub ZoomOut()
Dim dblDiff As Double
Dim iUnit As Long

Dim oldXMin As Double
Dim oldXMax As Double
Dim oldYMin As Double
Dim oldYMax As Double
Dim oldXUnit As Double
Dim oldXMinorUnit As Double
Dim oldYUnit As Double
Dim oldYMinorUnit As Double
Dim bBackOut As Boolean
   
   With graSlots.XAxis
      oldXMin = .min
      oldXMax = .Max
      oldXUnit = .unit
      oldXMinorUnit = .MinorUnit
   End With
   
   With graSlots.YAxis
      oldYMin = .min
      oldYMax = .Max
      oldYUnit = .unit
      oldYMinorUnit = .MinorUnit
   End With
   
   bBackOut = False
   
   With graSlots.XAxis
   
      dblDiff = .Max - .min
      'dblDiff = dblDiff * 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min)
      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      Else
         bBackOut = True
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
      End If
      
      .MinorUnit = .unit / 5
   End With
   
   
   With graSlots.YAxis
      dblDiff = .Max - .min
      'dblDiff = dblDiff * 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min)
      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      Else
         bBackOut = True
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
      End If
      
      .MinorUnit = .unit / 5
   End With
   
   If bBackOut Then
      With graSlots.XAxis
         .min = oldXMin
         .Max = oldXMax
         .unit = oldXUnit
         .MinorUnit = oldXMinorUnit
      End With
      
      With graSlots.YAxis
         .min = oldYMin
         .Max = oldYMax
         .unit = oldYUnit
         .MinorUnit = oldYMinorUnit
      End With
   Else
      graSlots.Refresh
   End If
   
End Sub


'-------------------------------------------------------------------------------
'  Add by Erwin , 23 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140923-7. Chart at Slot Layout should be able to zoom in, just like chart at Spider Plot
'-------------------------------------------------------------------------------
Private Sub ZoomIn()
Dim dblDiff As Double
Dim iUnit As Long

   With graSlots.XAxis
   
      dblDiff = .Max - .min
      dblDiff = dblDiff / 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min) * -1
      .Max = .Max + (dblDiff / 2) * Sgn(.Max) * -1
'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
      End If
      
      .MinorUnit = .unit / 5
   End With
   
   
   With graSlots.YAxis
'      dblDiff = .Max - .min
'      dblDiff = dblDiff / 2
'
'      .min = .min + (dblDiff / 2) * Sgn(.min)
'      .Max = .Max + (dblDiff / 2) * Sgn(.Max)
      dblDiff = .Max - .min
      dblDiff = dblDiff / 2
      
      .min = .min + (dblDiff / 2) * Sgn(.min) * -1
      .Max = .Max + (dblDiff / 2) * Sgn(.Max) * -1

'      .Unit = dblDiff / 10
'      .MinorUnit = .Unit / 10
      If (dblDiff \ 10) < 8 Then
         iUnit = (dblDiff \ 10)
         .unit = 10
      ElseIf (dblDiff \ 20) < 8 Then
         iUnit = (dblDiff \ 20)
         .unit = 20
      ElseIf (dblDiff \ 50) < 8 Then
         iUnit = (dblDiff \ 50)
         .unit = 50
      ElseIf (dblDiff \ 100) < 8 Then
         iUnit = (dblDiff \ 100)
         .unit = 100
      ElseIf (dblDiff \ 200) < 8 Then
         iUnit = (dblDiff \ 200)
         .unit = 200
      ElseIf (dblDiff \ 500) < 8 Then
         iUnit = (dblDiff \ 500)
         .unit = 500
      ElseIf (dblDiff \ 1000) < 8 Then
         iUnit = (dblDiff \ 1000)
         .unit = 1000
      ElseIf (dblDiff \ 2000) < 8 Then
         iUnit = (dblDiff \ 2000)
         .unit = 2000
      ElseIf (dblDiff \ 5000) < 8 Then
         iUnit = (dblDiff \ 5000)
         .unit = 5000
      ElseIf (dblDiff \ 10000) < 8 Then
         iUnit = (dblDiff \ 10000)
         .unit = 10000
      ElseIf (dblDiff \ 20000) < 8 Then
         iUnit = (dblDiff \ 20000)
         .unit = 20000
      ElseIf (dblDiff \ 50000) < 8 Then
         iUnit = (dblDiff \ 50000)
         .unit = 50000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .unit = (.Max - .min) \ iUnit   '200
      End If
      
      .MinorUnit = .unit / 5
   End With
   
   graSlots.Refresh
End Sub

