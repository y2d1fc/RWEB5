VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LogFTIR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Option Explicit
'
'Public sngX As Double
'Public sngY As Double
'Public sngDstX As Double
'Public sngDstY As Double
'
'Public sngTop As Double
'Public sngLeft As Double
'Public sngBottom As Double
'Public sngRight As Double
'
'Public lSectionBorderColor As Long  '= oSketch.SectionBorderColor
'Public lPlotCuttingColor As Long    '= oSketch.CuttingColor
'Public lPlotCuttingNoReturnColor As Long  '= oSketch.CuttingNoReturnColor
'Public dblMaxCuttingInterval As Double
'Public lBitBackColor As Long
'
'Public picContainer As PictureBox
'Public picCache As PictureBox
'
'Public Sub Draw()
''ARS-20140514
''FTIR
'    'to avoid flickering, we used picLithoCache hidden picturebox to draw lithology
'    'and when drawing process finish, then copy image from picLithoCache to picWellGraphic
'
'    If Not bIsVersion5_15 Then Exit Sub
'
'    ShowStatus "Drawing FTIR log, please wait..."
'
'    Dim isUseLithoGraph As Boolean
'
'    isUseLithoGraph = gIsUseLithograph    'PrepareLithoDictionary()
'
'    Dim dblAreaWidth As Double
'    Dim ScaleX As Double
'    Dim oCutting As CCutting
'    Dim sTxt As String
'
'    Dim lg As LithoGraph
'    Dim lithoX As Single
'    Dim lithoY As Single
'    Dim lithoWidth As Single
'    Dim lithoHeight As Single
'
'    Dim picTarget As PictureBox
'    Set picTarget = picCache   'picWellGraphic  '
'
'    picContainer.DrawStyle = vbSolid
'
'    'CalculateTopLeft
'
''    sngX = sglOffsetX + (sglOffsetFTIR - sglOffsetX) * sglFactorX
''    sngY = sglOffsetY
''    sngLeft = sngX
''    sngTop = sngY
''
''    'CalculateBottomRight
''    'sngDstX = sglOffsetX + (sglOffsetDeviation + sTwipsPerPixelX32 - sglOffsetX) * sglFactorX
''    'sngDstX = sngX + (sTwipsPerPixelX32 * sglFactorX)
''    sngDstX = sglOffsetX + (sglOffsetFTIR + (sTwipsPerPixelX32) - sglOffsetX) * sglFactorX
''    sngDstY = picWellGraphic.ScaleHeight - sglMarginBottom
''    sngRight = sngDstX
''    sngBottom = sngDstY
''
''    'DrawLogAreaBox
''    picWellGraphic.FillStyle = vbFSSolid
''    picWellGraphic.fillColor = oSketch.BitBackColor
''    picWellGraphic.Line (sngLeft, sngTop)-(sngRight, sngBottom), oSketch.SectionBorderColor, B  'F   'oSketch.SectionBorderColor
'
''    'Clear Log Area  -> for partial redraw
''    ClearLogArea picWellGraphic, sngLeft, sngTop, sngRight - sngLeft, sngBottom - sngTop, vbWhite
'
'    Me.Clear
'
'
'    Set lg = New LithoGraph
'    Set lg.Dictionary = gObjLithoDict
'
'      If picTarget Is picCache Then
'
'          'draw the cache Picturebox
'          'cache's height is from top line of log area, until bottom line + sglMarginBottom
'          'because some logs will be drawn exceed the bottom of log area
'          picTarget.Width = sngRight - sngLeft - sTwipsPerPixelX2
'          picTarget.Height = sngBottom - sngTop - sTwipsPerPixelY2 + sglMarginBottom
'
'          picTarget.Cls
'          ClearLogArea picTarget, 0, 0, picLithoCache.Width, picLithoCache.Height - sglMarginBottom, vbWhite
'
'          'redraw bottom line of logs, just to make sure that copied image does not erase the bottom line
'          Dim dblBottomLineY As Double
'          dblBottomLineY = sngBottom - sngTop - sTwipsPerPixelY
'
'          picTarget.FillStyle = vbFSSolid
'          picTarget.fillColor = oSketch.BitBackColor
'          picTarget.Line (0, dblBottomLineY)-(picTarget.Width, dblBottomLineY), oSketch.SectionBorderColor 'F   '
'
'          picTarget.Left = 100
'          picTarget.Top = sngTop
'          picTarget.Visible = False
'
'      End If
'
'    'DrawMaxValue
'''    picWellGraphic.FontSize = 7.5 '8
'''    picWellGraphic.FontBold = False
'''    sTxt = Trim$(CInt(dblMaxCuttingInterval))
'''    picWellGraphic.CurrentX = sngDstX - picWellGraphic.TextWidth(sTxt)
'''    picWellGraphic.CurrentY = sglOffsetY - (sTwipsPerPixelY2)
'''    picWellGraphic.Print sTxt
'
'
'    'DrawLogTitle()
'    On Error Resume Next
'    picWellGraphic.FontName = "Arial Narrow"
'    If Err.Number <> 0 Then
'       picWellGraphic.FontName = "Arial"
'    End If
'    On Error GoTo err_handler
'    picWellGraphic.FontSize = 10
'    picWellGraphic.FontBold = True
'    DrawClippedText picWellGraphic, sngX, sglOffsetY - (sTwipsPerPixelX2), sngDstX, 0, True, 0, "Litho"
'
'    If oSketch.Cuttings.Count > 0 Then
'
'       'startPoint = calculateStartPoint(oSketch.SurveyPoints(0))
'       sngX = sngLeft + (sTwipsPerPixelX)
'       'sngY = (((oSketch.SurveyPoints(1).MeasuredDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
'
'       picTarget.DrawStyle = vbSolid
'       picTarget.FillStyle = vbFSSolid
'       picTarget.fillColor = lPlotCuttingColor
'
'       For Each oCutting In oSketch.Cuttings
'
'            LockWindowUpdate picWellGraphic.hwnd
'
'            'startPoint Y
'            sngY = (((oCutting.IntervalTopDepth * sglFactorY) + sglOffsetY) \ sTwipsPerPixelY) * sTwipsPerPixelY
'
'            With oCutting
'                lithoX = sngX
'                lithoWidth = 1
'                If dblMaxCuttingInterval > 0 Then
''                   If Not .NoReturn Then
''                      scaleX = .SampleInterval / dblMaxCuttingInterval
''                   Else
''                      scaleX = 1
''                   End If
'                   ScaleX = 1   'always draw full from left to the right
'                   lithoWidth = ((sngDstX - sngX) - (sTwipsPerPixelX)) * ScaleX - sTwipsPerPixelX
'                Else
'                   lithoWidth = 0
'                End If
'                lithoY = sngY
'                lithoHeight = (.IntervalBottomDepth * sglFactorY) + sglOffsetY - sngY
'
'                 If Not isUseLithoGraph Then
'                    'if loading dictionary was failed, so draw cutting-like log
'                     If Not .NoReturn Then
'                        picTarget.Line (sngX, sngY)-((sngX + lithoWidth), (sngY + lithoHeight)), lPlotCuttingColor, B 'F     'vbGreen, B
'                     Else
'                        picTarget.fillColor = lPlotCuttingNoReturnColor
'                        picTarget.Line (lithoX, lithoY)-((lithoX + lithoWidth), (lithoY + lithoHeight)), lPlotCuttingNoReturnColor, B
'                        picTarget.fillColor = lPlotCuttingColor
'                     End If
'                 Else
'                     If Not rsLithos Is Nothing Then
'                        If rsLithos.RecordCount > 0 Then
'                           rsLithos.Filter = "CDAuto='" & oCutting.CuttingID & "'"
'                           rsLithos.Sort = "Lithology_pc desc, seq asc"
'
'                           If Not rsLithos.EOF Then
'                              rsLithos.MoveFirst
'
'                              LockWindowUpdate picWellGraphic.hwnd
'                              If picTarget Is picLithoCache Then
'                                 lg.Tile CStr(rsLithos("Lithology")), picTarget, lithoX - sngLeft, lithoY - sngTop, lithoWidth, lithoHeight
'                              Else
'                                 lg.Tile CStr(rsLithos("Lithology")), picTarget, lithoX, lithoY, lithoWidth, lithoHeight
'                              End If
'
'                            End If
'
'                        End If
'                        rsLithos.Filter = adFilterNone
'                      End If
'
'                 End If
'
'            End With
'
'         DoEvents
'
'       Next
'
'      'get available lithology from dictionary
'      If Not gObjLithoDict Is Nothing Then
'         Set adrLU_Litho = gObjLithoDict.Items
'      End If
'
'      If picTarget Is picLithoCache Then
'         'copy image from cache picturebox to litho log area in wellsketch
'         picWellGraphic.PaintPicture picTarget.Image, sngLeft + sTwipsPerPixelX, sngTop + sTwipsPerPixelY
'      End If
'    End If
'
'exit_sub:
'   LockWindowUpdate 0
''    DebugPrintTime "DrawLithology finish"
'    ShowStatus ""
'   Exit Sub
'
'err_handler:
'   LogError Err.Number, Err.Description, "DrawLithology", 1
'   Resume exit_sub
'End Sub
'
'Public Sub Clear()
'   picContainer.FillStyle = vbFSSolid
'   picContainer.fillColor = lBitBackColor
'   picContainer.Line (sngLeft, sngTop)-(sngRight, sngBottom), lSectionBorderColor, B  'F   'oSketch.SectionBorderColor
'
'   'Clear Log Area  -> for partial redraw
'   ClearLogArea picContainer, sngLeft, sngTop, sngRight - sngLeft, sngBottom - sngTop, vbWhite
'End Sub
'
'Public Function GetData() As Object
'
'End Function
'
'Public Sub Init(pContainer As Object)  ', pTop As Double, pLeft As Double, pBottom As Double, pRight As Double
'
'End Sub
'
'
'
'Private Sub ClearLogArea(ByVal pic As PictureBox, _
'   ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single, _
'   Optional ByVal fillColor As Long = vbWhite)
'
'
'   Dim startX As Single
'   Dim startY As Single
'   Dim endX As Single
'   Dim endY As Single
'
'   startX = X + sTwipsPerPixelX
'   startY = Y + sTwipsPerPixelY
'   endX = X + Width - sTwipsPerPixelX
'   endY = Y + Height - sTwipsPerPixelY
'
'   'log area box
'   pic.Line (startX, startY)-(endX, endY), fillColor, BF
'
'
'
'   startY = endY + (2 * sTwipsPerPixelY)
'   endY = endY + sglMarginBottom
'
'   'empty space below log
'   '&HEBF5FE
'   pic.Line (X, startY)-(endX, endY), &HEBF5FE, BF
'
'End Sub
