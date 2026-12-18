VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ElementGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const IMG_OPACITY As String = "100"
Private cImage As c32bppDIB
Private m_Dictionary As LithoDictionary
Private m_LithoGraph As LithoGraph

Private Declare Function BitBlt Lib "gdi32.dll" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long

'Private debugCounter As Integer

Public Property Set Dictionary(Value As LithoDictionary)
   Set m_Dictionary = Value
End Property

Public Property Get Dictionary() As LithoDictionary
   Set Dictionary = m_Dictionary
End Property

Public Function LoadImageFromFile(sFile As String) As Boolean
    LoadImageFromFile = m_LithoGraph.LoadImageFromFile(sFile)
    'Set cImage = New c32bppDIB
    'LoadImageFromFile = cImage.LoadPicture_File(sFile, 256, 256)
End Function

Public Function LoadImageFromStream(imgData() As Byte) As Boolean
    LoadImageFromStream = m_LithoGraph.LoadImageFromStream(imgData)
    'Set cImage = New c32bppDIB
    'LoadImageFromStream = cImage.LoadPicture_Stream(imgData, 256, 256)
End Function

Public Function LoadImageFromClipboard() As Boolean
    LoadImageFromClipboard = m_LithoGraph.LoadImageFromClipboard
    'Set cImage = New c32bppDIB
    'LoadImageFromClipboard = cImage.LoadPicture_ClipBoard()
End Function

Public Function SaveToStream_PNG(outStream() As Byte) As Boolean
    If Not cImage Is Nothing Then
        SaveToStream_PNG = m_LithoGraph.SaveToStream_PNG(outStream)
    '    SaveToStream_PNG = cImage.SaveToStream_PNG(outStream)
    End If
End Function

Public Function GetHeight() As Long
    If Not cImage Is Nothing Then
        GetHeight = m_LithoGraph.GetHeight
        'GetHeight = cImage.Height
    End If
End Function

Public Function GetWidth() As Long
    If Not cImage Is Nothing Then
        GetWidth = m_LithoGraph.GetWidth
        'GetWidth = cImage.Width
    End If
End Function

'AS-20141009 add crop function
Public Function Crop(ByVal width As Long, ByVal height As Long) As Boolean
   If Not cImage Is Nothing Then
        Crop = m_LithoGraph.Crop(width, height)
        'Crop = cImage.Crop(Width, Height)
    End If
End Function

Public Sub Draw(ByRef pictBox As Object, Optional isStretch As Boolean = False, Optional isCenter As Boolean = True)
    
    'if isStretch = true, then isCenter is ignored
    
    On Error GoTo err_handler
    
    m_LithoGraph.Draw pictBox, isStretch, isCenter
    
'    Dim pTarget As PictureBox
'    Set pTarget = pictBox
'    pTarget.AutoRedraw = True
'
'    Dim imgWidth As Long
'    Dim imgHeight As Long
'    Dim startX As Long
'    Dim startY As Long
'
'    If isStretch Then
'        cImage.ScaleImage pTarget.ScaleWidth, pTarget.ScaleHeight, imgWidth, imgHeight, ScaleStretch
'        imgWidth = pTarget.ScaleX(pTarget.ScaleWidth, pTarget.ScaleMode, vbPixels)
'        imgHeight = pTarget.ScaleY(pTarget.ScaleHeight, pTarget.ScaleMode, vbPixels)
'
'        RenderImage cImage, pTarget, 0, 0, imgWidth, imgHeight
'    Else
'        cImage.ScaleImage pTarget.ScaleWidth, pTarget.ScaleHeight, imgWidth, imgHeight, scaleDownAsNeeded
'
'        If Not isCenter Then
'            startX = 0
'            startY = 0
'        Else
'            startX = (pictBox.Width / Screen.TwipsPerPixelX - imgWidth) / 2
'            startY = (pictBox.Height / Screen.TwipsPerPixelY - imgHeight) / 2
'        End If
'
'        RenderImage cImage, pTarget, startX, startY, imgWidth, imgHeight
'    End If
'    pTarget.Refresh
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "CompletionElementGraph.Draw"
    Resume exit_sub
    
End Sub

Public Sub Tile(lithoCode As String, ByRef pictBox As Object, _
    ByVal startX As Long, ByVal startY As Long, ByVal areaWidth As Long, _
    ByVal areaHeight As Long)
    
    m_LithoGraph.Tile lithoCode, pictBox, startX, startY, areaWidth, areaHeight
    
    'using DIBCollection that is a preloaded DIB object
'    If m_Dictionary Is Nothing Then
'      Err.Raise vbObjectError + 1000, "PDSILithoGraph.LithoGraph", "Lithology dictionary is not defined in LithoGraph class"
'    End If
'
'    If m_Dictionary.DibCollection Is Nothing Then
'      Err.Raise vbObjectError + 2000, "PDSILithoGraph.LithoGraph", "Dictionary image collection is not set"
'    End If
'
'    Set cImage = m_Dictionary.DibCollection.Item(lithoCode)
'    If cImage Is Nothing Then
'      Exit Sub
'    End If
'
''    debugCounter = debugCounter + 1
''    DebugPrintTime CStr(debugCounter) & ". Tile start"
'
'    Fill pictBox, startX, startY, areaWidth, areaHeight
    
''    DebugPrintTime CStr(debugCounter) & ". Tile finish"
''
''    If debugCounter = 100 Then
''      debugCounter = debugCounter
''    End If
End Sub

Public Sub Fill(ByRef pictBox As Object, _
    ByVal startX As Long, ByVal startY As Long, ByVal areaWidth As Long, _
    ByVal areaHeight As Long)   ', picDummy As Object
    
    'only draw area using cImage object that must be defined previously
    'so, we must execute LoadFrom_Stream before using this method
    
    On Error GoTo err_handler
    
    m_LithoGraph.Fill pictBox, startX, startY, areaWidth, areaHeight
    
'    Dim imgWidth As Long
'    Dim imgHeight As Long
'    Dim renderWidth As Long
'    Dim renderHeight As Long
'    Dim endX As Long
'    Dim endY As Long
'    Dim currentX As Long
'    Dim currentY As Long
'
'
'    pictBox.AutoRedraw = True
'
'    endX = pictBox.ScaleX(startX + areaWidth, pictBox.ScaleMode, vbPixels)
'    endY = pictBox.ScaleY(startY + areaHeight, pictBox.ScaleMode, vbPixels)
'    startX = pictBox.ScaleX(startX, pictBox.ScaleMode, vbPixels)
'    startY = pictBox.ScaleY(startY, pictBox.ScaleMode, vbPixels)
'
'    imgWidth = cImage.Width
'    imgHeight = cImage.Height
'
'    If imgWidth <> 0 And imgHeight <> 0 Then
'
'        currentX = startX
'        currentY = startY
'
'        Dim blnTrimResult As Boolean
'        Dim isCropped As Boolean
'
'        For currentY = startY To endY - 1 Step imgHeight
'
'            For currentX = startX To endX - 1 Step imgWidth
'
'                isCropped = False
'
'                If currentX + imgWidth > endX Then
'                    renderWidth = endX - currentX
'                    isCropped = True
'                Else
'                    renderWidth = imgWidth
'                End If
'
'                If currentY + imgHeight > endY Then
'                    renderHeight = endY - currentY
'                    isCropped = True
'                Else
'                    renderHeight = imgHeight
'                End If
'
'                If Not isCropped Then
'                    cImage.Render pictBox.hDC, currentX, currentY, renderWidth, renderHeight
'                Else
'                    Dim cImage2 As New c32bppDIB
'                    'DebugPrintTime "CopyImage start"
'                    cImage.CopyImageTo cImage2
'                    'DebugPrintTime "CopyImage finish"
'
'                    'DebugPrintTime "Crop start"
'                    cImage2.Crop renderWidth, renderHeight
'                    'DebugPrintTime "Crop finish"
'
'                    cImage2.Render pictBox.hDC, currentX, currentY, renderWidth, renderHeight
'
'                End If
'
'            Next
'
'        Next
'
'    End If
'
'    pictBox.Refresh
'
'    cImage2.EraseDIB
'    cImage2.DestroyDIB
'    cImage2.DestroyGDIplusToken cImage2.gdiToken
'    Set cImage2 = Nothing
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "CompletionElementGraph.Fill"
    Resume exit_sub
    
End Sub

Private Sub TilesImageDIB(ByRef SrcPictureBox As Object, ByRef DstPictureBox As Object, ByVal width As Long, ByVal height As Long)
'by LaVolpe
'source page: http://www.vbforums.com/showthread.php?669336-RESOLVED-VB6-DIB-s-Tiles-an-image
'source post: http://www.vbforums.com/showthread.php?669336-RESOLVED-VB6-DIB-s-Tiles-an-image&p=4116404&viewfull=1#post4116404

   
    Dim X As Long, Y As Long, tileCx As Long, tileCy As Long
    Dim unitsTiled As Long
    
    SrcPictureBox.Picture = SrcPictureBox.Image
    
    ' ensure all measurements are in pixels, regardless of pictureboxes' scalemode
    
    tileCx = SrcPictureBox.ScaleX(SrcPictureBox.Picture.width, vbHimetric, vbPixels)
    tileCy = SrcPictureBox.ScaleY(SrcPictureBox.Picture.height, vbHimetric, vbPixels)

    ' sanity checks

' If the DstPictureBox scalemode is always pixels, you can skip the next 6 lines
    X = DstPictureBox.ScaleX(DstPictureBox.ScaleWidth, DstPictureBox.ScaleMode, vbPixels)
    Y = DstPictureBox.ScaleY(DstPictureBox.ScaleHeight, DstPictureBox.ScaleMode, vbPixels)
    width = DstPictureBox.ScaleX(width, DstPictureBox.ScaleMode, vbPixels)
    height = DstPictureBox.ScaleY(height, DstPictureBox.ScaleMode, vbPixels)
    If width > X Then width = X
    If height > Y Then height = Y
' /////////////////////////////////////////////////////////////////////

' If the DstPictureBox scalemode is always pixels & you removed the above 6 lines,
' then un-rem these next 2 lines
    ' If Width > DstPictureBox.ScaleWidth Then Width = DstPictureBox.ScaleWidth
    ' If Height > DstPictureBox.ScaleHeight Then Height = DstPictureBox.ScaleHeight
' /////////////////////////////////////////////////////////////////////

    ' draw first tile. DstPictureBox.AutoRedraw must be true
    DstPictureBox.PaintPicture SrcPictureBox.Picture, 0, 0

    ' Blt horizontally incrementing pixels copied by power of 2 each iteration
    unitsTiled = tileCx
    Do Until unitsTiled + unitsTiled > width
        BitBlt DstPictureBox.hDC, unitsTiled, 0, unitsTiled, tileCy, DstPictureBox.hDC, 0, 0, vbSrcCopy
        unitsTiled = unitsTiled + unitsTiled
    Loop
    If unitsTiled < width Then
        BitBlt DstPictureBox.hDC, unitsTiled, 0, width - unitsTiled, tileCy, DstPictureBox.hDC, 0, 0, vbSrcCopy
    End If

    ' Blt vertically incrementing pixels copied by power of 2 each iteration
    unitsTiled = tileCy
    Do Until unitsTiled + unitsTiled > height
        BitBlt DstPictureBox.hDC, 0, unitsTiled, width, unitsTiled, DstPictureBox.hDC, 0, 0, vbSrcCopy
        unitsTiled = unitsTiled + unitsTiled
    Loop
    If unitsTiled < height Then
        BitBlt DstPictureBox.hDC, 0, unitsTiled, width, height - unitsTiled, DstPictureBox.hDC, 0, 0, vbSrcCopy
    End If
    
    ' refresh destination as needed

End Sub

Private Sub FillEx(ByRef pictBox As Object, _
    ByVal startX As Long, ByVal startY As Long, ByVal areaWidth As Long, ByVal areaHeight As Long, _
    ByVal desiredImageWidth As Long, ByVal desiredImageHeight As Long)

'    newFill pictBox, startX, startY, areaWidth, areaHeight
'    Exit Sub

    Dim imgWidth As Long
    Dim imgHeight As Long
    Dim iX As Long
    Dim iY As Long
    Dim endX As Long
    Dim endY As Long

    Dim pTarget As PictureBox
    
    Set pTarget = pictBox
    pTarget.AutoRedraw = True
    
    endX = pTarget.ScaleX(startX + areaWidth, pTarget.ScaleMode, vbPixels)
    endY = pTarget.ScaleY(startY + areaHeight, pTarget.ScaleMode, vbPixels)
    startX = pTarget.ScaleX(startX, pTarget.ScaleMode, vbPixels)
    startY = pTarget.ScaleY(startY, pTarget.ScaleMode, vbPixels)
    
    cImage.ScaleImage endX - startX, endY - startY, imgWidth, imgHeight, scaleDownAsNeeded
    
    iX = startX
    iY = startY

    If imgWidth <> 0 And imgHeight <> 0 Then
        Do While iY < endY
            Do While iX < endX
    
                If iX + desiredImageWidth > endX Then
                    imgWidth = endX - iX
                Else
                    imgWidth = desiredImageWidth
                End If
    
                If iY + desiredImageHeight > endY Then
                    imgHeight = endY - iY
                Else
                    imgHeight = desiredImageHeight
                End If
    
                RenderImage cImage, pTarget, iX, iY, imgWidth, imgHeight
    
                iX = iX + imgWidth
            Loop
    
            iX = startX
            iY = iY + imgHeight
        Loop
    End If
 
    pTarget.Refresh
End Sub


Private Function ReadFile(sFile As String) As Byte()
    Dim fileNum As Integer
    Dim fileLength As Integer
    Dim bytes() As Byte
    Dim Data As Byte
    Dim i As Long
    
    fileNum = FreeFile
    Open sFile For Binary As fileNum
    fileLength = LOF(fileNum)
    ReDim bytes(fileLength)
    i = 0
    Do While Not EOF(fileNum)
      Get fileNum, , Data
      bytes(i) = Data
      i = i + 1
    Loop
    Close fileNum
    
    ReadFile = bytes
End Function

Private Sub RenderImage(cImage As c32bppDIB, pTarget As PictureBox, dstX As Long, dstY As Long, width As Long, height As Long)
    cImage.Render pTarget.hDC, dstX, dstY, width, height
End Sub



