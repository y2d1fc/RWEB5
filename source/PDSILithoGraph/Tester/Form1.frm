VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4605
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6630
   LinkTopic       =   "Form1"
   ScaleHeight     =   4605
   ScaleWidth      =   6630
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Height          =   3375
      Left            =   180
      ScaleHeight     =   3315
      ScaleWidth      =   5925
      TabIndex        =   0
      Top             =   210
      Width           =   5985
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const IMG_FILENAME As String = "L499.PNG"
Private Const IMG_OPACITY As String = "100"
Private objLithoGraph As LithoGraph

Private Sub Form_Load()
    Dim sFile As String
    Const maxX As Long = 6
    
    sFile = App.Path & "\" & IMG_FILENAME
    
    Dim startX As Long
    Dim startY As Long
    Dim endX As Long
    Dim endY As Long
    Dim iWidth As Long
    Dim iHeight As Long
    
    startX = 10
    startY = 100
    endX = 1600
    endY = 535
    iWidth = 10
    iHeight = 5
    
    Dim imgData() As Byte
    imgData = readFile(sFile)
    
    Set objLithoGraph = New LithoGraph
    
    If objLithoGraph.LoadImageFromStream(imgData) Then
    
        objLithoGraph.Fill Picture1, startX, startY, endX, endY
        
    End If

    Picture1.Line (startX, startY)-(endX, endY), vbGreen, B
End Sub

'Public Function LoadImageFromFile(sFile As String) As c32bppDIB
'    Dim cImage As c32bppDIB
'    Set cImage = New c32bppDIB
'    If cImage.LoadPicture_File(sFile, 256, 256) = True Then
'        Set LoadImageFromFile = cImage
'    Else
'        Set LoadImageFromFile = Nothing
'    End If
'End Function
'
'Public Function LoadImageFromStream(imgData() As Byte) As c32bppDIB
'    Dim cImage As c32bppDIB
'    Set cImage = New c32bppDIB
'    If cImage.LoadPicture_Stream(imgData, 256, 256) = True Then
'        Set LoadImageFromStream = cImage
'    Else
'        Set LoadImageFromStream = Nothing
'    End If
'End Function
'
'Public Sub TileAreaWithImage(cImage As c32bppDIB, pTarget As PictureBox, _
'    ByVal startX As Long, ByVal startY As Long, ByVal endX As Long, ByVal endY As Long, _
'    ByVal desiredImageWidth As Long, ByVal desiredImageHeight As Long)
'
'    Dim imgWidth As Long
'    Dim imgHeight As Long
'    Dim iX As Long
'    Dim iY As Long
'
'    pTarget.AutoRedraw = True
'
'    startX = ScaleX(startX, pTarget.ScaleMode, vbPixels)
'    startY = ScaleY(startY, pTarget.ScaleMode, vbPixels)
'    endX = ScaleX(endX, pTarget.ScaleMode, vbPixels)
'    endY = ScaleY(endY, pTarget.ScaleMode, vbPixels)
'
'    cImage.ScaleImage (endX - startX), (endY - startY), imgWidth, imgHeight, scaleDownAsNeeded
'
'    iX = startX
'    iY = startY
'
'    Do While iY < endY
'        Do While iX < endX
'
'            If iX + desiredImageWidth > endX Then
'                imgWidth = endX - iX
'            Else
'                imgWidth = desiredImageWidth
'            End If
'
'            If iY + desiredImageHeight > endY Then
'                imgHeight = endY - iY
'            Else
'                imgHeight = desiredImageHeight
'            End If
'
'            renderImage cImage, pTarget, iX, iY, imgWidth, imgHeight
'
'            iX = iX + imgWidth
'        Loop
'
'        iX = startX
'        iY = iY + imgHeight
'    Loop
'
'End Sub
'
'
Private Function readFile(sFile As String) As Byte()
    Dim fileNum As Integer
    Dim fileLength As Integer
    Dim bytes() As Byte
    Dim data As Byte
    Dim i As Long

    fileNum = FreeFile
    Open sFile For Binary As fileNum
    fileLength = LOF(fileNum)
    ReDim bytes(fileLength)
    i = 0
    Do While Not EOF(fileNum)
      Get fileNum, , data
      bytes(i) = data
      i = i + 1
    Loop
    Close fileNum

    readFile = bytes
End Function

'Private Sub renderImage(cImage As c32bppDIB, pTarget As PictureBox, dstX As Long, dstY As Long, width As Long, height As Long)
'    cImage.Render pTarget.hDC, dstX, dstY, width, height
'End Sub



