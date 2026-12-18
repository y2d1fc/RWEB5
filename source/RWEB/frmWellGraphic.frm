VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmWellGraphic 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Well Graphic"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   300
   ClientWidth     =   10305
   Icon            =   "frmWellGraphic.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   10305
   ShowInTaskbar   =   0   'False
   Begin MSComctlLib.Slider sldY 
      Height          =   435
      Left            =   5580
      TabIndex        =   5
      Top             =   7710
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   767
      _Version        =   393216
      LargeChange     =   19
      SmallChange     =   5
      Min             =   1
      Max             =   100
      SelStart        =   1
      TickFrequency   =   10
      Value           =   1
   End
   Begin MSComctlLib.Slider sldX 
      Height          =   435
      Left            =   2550
      TabIndex        =   4
      Top             =   7710
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   767
      _Version        =   393216
      LargeChange     =   19
      SmallChange     =   5
      Min             =   1
      Max             =   100
      SelStart        =   1
      TickFrequency   =   10
      Value           =   1
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   435
      Left            =   8580
      TabIndex        =   1
      Top             =   7590
      Width           =   1515
   End
   Begin VB.PictureBox picWellGraphic 
      AutoRedraw      =   -1  'True
      Height          =   7305
      Left            =   90
      ScaleHeight     =   483
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   669
      TabIndex        =   0
      Top             =   90
      Width           =   10095
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Scale Y"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   6240
      TabIndex        =   7
      Top             =   8220
      Width           =   885
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Scale X"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   3090
      TabIndex        =   6
      Top             =   8190
      Width           =   885
   End
   Begin VB.Label lblY 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label2"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   7740
      Width           =   2025
   End
   Begin VB.Label lblX 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   7530
      Width           =   2025
   End
End
Attribute VB_Name = "frmWellGraphic"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Casing() As Variant
Private Formations() As Variant
Dim CX, CY, Msg, XPos, YPos   ' Declare variables.
Dim dTD As Double
Dim aCasing() As Variant
Dim sRig As String
Dim dWaterDepth As Double
Dim dAirGap As Double
Dim vText As Variant
Dim rs As ADODB.Recordset
Dim ThisModule As String
Dim picDatum As Double
Dim cu As UOM


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub Form_Load()
   'Get well Information
   'What is the TD
   'What is the water depth
   'What is the Airgap
   'What is the GL
   'How may casing strings
   'What are the hole sizes
   Dim y As Integer
   Dim sMsg As String
   On Error GoTo err_handler
   Set cu = New UOM
   cu.Load
   GetWellData
   GetCasingData
   'GetFormations
   'Draw well sketch
   picWellGraphic.ScaleMode = vbUser
   picWellGraphic.ScaleHeight = dTD
   picWellGraphic.ScaleWidth = 1000
   sldX.Value = 100
   sldY.Value = 100

exit_sub:
   Exit Sub
 
err_handler:
   If Err = -2147467259 Then
      RWEB_Close 'cn = Nothing
      RWEB_Open
      Resume Next
   ElseIf Err <> 0 Then ' another error
      ThisModule = Me.Name & ".FormLoad"
      LogError Err.Number, Err.Description, ThisModule
      Resume exit_sub
   End If


End Sub

Private Sub Form_Resize()
Dim y As Integer, i As Integer, X As Double
Dim Casingwidths As Integer
'Dim picDatum As Double
On Error GoTo err_handler
'Resize the forms controls

With Me
   If .WindowState <> vbMinimized And .Visible = True Then
      cmdClose.Move .Width - (.Width * 0.1), .Height - (.Height * 0.13), .Width * 0.075, .Height * 0.05
      lblX.Move .Width - (.Width * 0.99), .Height - (.Height * 0.13), .Width * 0.1, .Height * 0.025
      lblY.Move .Width - (.Width * 0.99), .Height - (.Height * 0.09), .Width * 0.1, .Height * 0.025
      picWellGraphic.Move .Width - (.Width * 0.99), .Height - (.Height * 0.99), .Width * 0.97, .Height * 0.85
      sldX.Move Me.Width - (.Width * 0.7), .Height - (.Height * 0.13), .Width * 0.2, .Height * 0.05
      sldY.Move Me.Width - (.Width * 0.4), .Height - (.Height * 0.13), .Width * 0.2, .Height * 0.05
      Label1.Move Me.Width - (.Width * 0.65), .Height - (.Height * 0.08), .Width * 0.1, .Height * 0.025
      Label2.Move Me.Width - (.Width * 0.35), .Height - (.Height * 0.08), .Width * 0.1, .Height * 0.025
   End If
End With

With picWellGraphic
   .BackColor = vbWhite
   .AutoRedraw = True
   .Cls
   .ScaleHeight = dTD * ((sldY.Value + 5) / 100)
   .ScaleWidth = 1000 * (sldX.Value / 100)
   .CurrentX = 0
   .CurrentY = 0
   .FontName = "Arial Narrow"
   .FontSize = 7
   picDatum = 150
   
   'Draw the well Name and Logo.
   .FontName = "Arial"
   .FontBold = True
   .FontSize = 10
   .FillColor = vbBlack
   .DrawStyle = vbSolid
   .CurrentY = ((picDatum - 50) - (.TextHeight(sRig) / 2))
   .CurrentX = 100
   picWellGraphic.Print sRig
   .FontName = "Arial Narrow"
   .FontSize = 8
   .FontBold = False
   'Draw depth scales
   picWellGraphic.Line (5, picDatum)-(5, picWellGraphic.ScaleHeight)
   For y = 0 To .ScaleHeight Step 500
       picWellGraphic.Line (5, y + picDatum)-(15, y + picDatum)
       'DoEvents
   Next y
   For y = 0 To .ScaleHeight Step 100
       picWellGraphic.Line (5, y + picDatum)-(10, y + picDatum)
       'DoEvents
   Next y
   For y = 0 To .ScaleHeight Step 1000
       picWellGraphic.Line (5, y + picDatum)-(20, y + picDatum)
       .CurrentX = 22
       .CurrentY = (y + picDatum) - (.TextHeight(y) / 2)
       picWellGraphic.Print Str(y)
       'DoEvents
   Next y
   
   'Draw rig
   .FillStyle = vbFSSolid
   .FillColor = vbBlue
   picWellGraphic.Line (100, picDatum)-(200, (dAirGap * 0.5) + picDatum), , B
   picWellGraphic.Line (100, (dAirGap * 0.5) + picDatum)-(120, (dAirGap + picDatum + 20)), , B
   picWellGraphic.Line (180, (dAirGap * 0.5) + picDatum)-(200, (dAirGap + picDatum + 20)), , B
   
   
   'Draw SeaBed and Sea Level Lines
   .FillColor = vbBlack
   .DrawStyle = vbDot
   picWellGraphic.Line (5, dAirGap + picDatum)-(220, dAirGap + picDatum)
   .CurrentY = ((dAirGap + picDatum) - (.TextHeight(dAirGap) / 2))
   picWellGraphic.Print " Sealevel " & dAirGap
   picWellGraphic.Line (5, dWaterDepth + picDatum)-(220, dWaterDepth + picDatum)
   .CurrentY = ((dWaterDepth + picDatum) - (.TextHeight(dWaterDepth) / 2))
   picWellGraphic.Print " Seabed " & dWaterDepth
   .DrawStyle = vbSolid
   
   Casingwidths = 60
   X = 0.1
   'Draw the Riser
   picWellGraphic.Line (122, picDatum)-(122, dWaterDepth + picDatum)
   picWellGraphic.Line (178, picDatum)-(178, dWaterDepth + picDatum)
   
   
   'draw the casing
   'draw the left outer side followed by the right outer side
   If Not UBound(aCasing, 1) = 0 Then
       For i = LBound(aCasing, 1) To UBound(aCasing, 1)
               picWellGraphic.Line (122 + (Casingwidths * X), dWaterDepth + picDatum)-(122 + (Casingwidths * X), picDatum + aCasing(i, 2))
               DrawTriangleLeft picWellGraphic.CurrentX, picWellGraphic.CurrentY
               picWellGraphic.Line (178 - (Casingwidths * X), dWaterDepth + picDatum)-(178 - (Casingwidths * X), picDatum + aCasing(i, 2))
               DrawTriangleRight .CurrentX, .CurrentY
               X = X + 0.05
               .FillColor = vbBlack
               .DrawStyle = vbDot
               picWellGraphic.Line (5, .CurrentY + 30)-(220, .CurrentY + 30)
               .CurrentY = (.CurrentY - (.TextHeight(dWaterDepth) / 2))
               picWellGraphic.Print " " & aCasing(i, 1) & " set at " & aCasing(i, 2) & " MDRT (" & aCasing(i, 5) & " TVDRT) "
               .FillColor = vbBlack
               .DrawStyle = vbSolid
               If i = UBound(aCasing, 1) Then
                   picWellGraphic.Line (122 + (Casingwidths * X), aCasing(i, 6) + picDatum)-(122 + (Casingwidths * X), picDatum + dTD)
                   'DrawTriangleLeft picWellGraphic.CurrentX, picWellGraphic.CurrentY
                   picWellGraphic.Line (178 - (Casingwidths * X), aCasing(i, 6) + picDatum)-(178 - (Casingwidths * X), picDatum + dTD)
                   'DrawTriangleRight picWellGraphic.CurrentX, picWellGraphic.CurrentY
                   .FillColor = vbBlack
                   .DrawStyle = vbDot
                   picWellGraphic.Line (5, .CurrentY)-(220, .CurrentY)
                   .CurrentY = (.CurrentY - (.TextHeight(dWaterDepth) / 2))
                   picWellGraphic.Print " Planned TD " & dTD
                   .FillColor = vbBlack
                   .DrawStyle = vbSolid
               End If
       Next i
   End If
End With



exit_sub:
    Exit Sub

err_handler:
    ThisModule = Me.Name & ".Resize"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub

End Sub

Private Sub picWellGraphic_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
lblX.Caption = "X : " & Format(X, "##.#")
lblY.Caption = "Y : " & Format(y - picDatum, "##.#")
End Sub

Private Sub GetWellData()
Dim sSQL As String
Set rs = New ADODB.Recordset
RWEB_Open
sSQL = "SELECT [Planned_TD],[Rig_Name], [Water_Depth], [Rig_RT_Above_Datum]" _
    & " FROM Well_Table " _
    & " WHERE Seq = " & SqlChar(WellID)
rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
dTD = cu.getX("Well_Table", "Planned_TD", rs![Planned_TD])
sRig = rs![Rig_Name]
dWaterDepth = cu.getX("Well_Table", "Water_Depth", rs![Water_Depth])
dAirGap = cu.getX("Well_Table", "Rig_RT_Above_Datum", rs![Rig_RT_Above_datum])
Set rs = Nothing
RWEB_Close
End Sub

Private Sub sldX_Change()
Form_Resize
End Sub

Private Sub sldY_Change()
Form_Resize
End Sub

Private Sub GetCasingData()
Dim sSQL As String
Dim X As Integer, y As Integer, N As Integer, i As Integer
Set rs = New ADODB.Recordset
RWEB_Open
sSQL = "SELECT HoleID, String, Shoe, " _
  & "Casing_OD, Hole_Size, Shoe_Depth_TVDRT, " _
  & "Hole_Depth, Hole_Depth_TVDRT " _
  & "FROM Well_Casing_Table " _
  & "WHERE HoleID = '" & HoleId & "' " _
  & " ORDER BY Shoe"
rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'RWEB_Close
On Error Resume Next
rs.MoveLast
On Error GoTo 0
If Not rs.EOF Then
    N = rs.RecordCount
    ReDim aCasing(1 To N, 1 To 7) As Variant
    rs.MoveFirst
    For i = 1 To N
        For y = 1 To 7
            If y = 1 Then
                aCasing(i, y) = rs.Fields(y)
            Else
                aCasing(i, y) = cu.getX("Well_Casing_Table", rs.Fields(y).Name, rs.Fields(y))
            End If
        Next y
        rs.MoveNext
    Next i
Else
    ReDim aCasing(0, 0) As Variant
End If
Set rs = Nothing
RWEB_Close
End Sub

Private Sub DrawTriangleLeft(ByRef CurrentX As Double, ByRef CurrentY As Double)
    picWellGraphic.Line (CurrentX, CurrentY)-(CurrentX - 3, CurrentY - 30), , B
End Sub

Private Sub DrawTriangleRight(ByRef CurrentX As Double, ByRef CurrentY As Double)
    picWellGraphic.Line (CurrentX, CurrentY)-(CurrentX + 3, CurrentY - 30), , B
End Sub
