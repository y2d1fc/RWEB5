Attribute VB_Name = "modLitho"
Option Explicit

Private Declare Sub GetLocalTime Lib "Kernel32" (lpSystemTime As SYSTEMTIME)  'ARS-20130701

'Add by Erwin, March 22,2016
'Used as flag of file .ltd,
'  - if have number of field is 4 , then  IsOldVersion = True
'  - if have number of field is more than 4 , then  IsOldVersion = True, there additional field "ImageType",varchar,5
Public IsOldVersion As Boolean

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

'Public dibCollection As c32bppDIBCollection

Public Function ReadFile(sFile As String) As Byte()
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

Public Sub WriteFile(ByVal strPath As String, ByRef arrData() As Byte)

    Dim lngFile As Long
   
    ' open the file
    lngFile = FreeFile()
    Open strPath For Binary Access Write As lngFile
   
    ' write blob
    Put lngFile, , arrData
   
    ' close file
    Close lngFile

End Sub

'Public Sub LoadDIBCollection(oData As ADODB.Recordset)
'   If dibCollection Is Nothing Then
'      Set dibCollection = New c32bppDIBCollection
'   End If
'End Sub

Public Sub DebugPrintTime(Msg As String)
   Dim MyTime As SYSTEMTIME
   GetLocalTime MyTime
   Debug.Print Msg & ": " & MyTime.wHour & ":" & MyTime.wMinute & ":" & MyTime.wSecond & "." & MyTime.wMilliseconds
End Sub
