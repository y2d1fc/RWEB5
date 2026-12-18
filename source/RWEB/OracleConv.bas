Attribute VB_Name = "Module1"
Option Explicit


Type typGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Dim retGUID As typGUID
Declare Function CoCreateGuid Lib "OLE32.DLL" (retGUID As typGUID) As Long

Declare Sub CopyMemory Lib "Kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)


Function ByteArray2GUID(bytArray() As Byte) As String

Dim i As Integer
Dim j As Integer
Dim strGUID As String
Dim OffSet As Integer
Dim sGuid(0 To 2) As Byte

    sGuid(0) = 3
    sGuid(1) = 5
    sGuid(2) = 7
    
    OffSet = 0
    strGUID = ""
    
    'AABBCCDD-AABB-CCDD-XXXX-XXXXXXXXXXXX 'Access view.
    'DDCCBBAA-BBAA-DDCC-XXXX-XXXXXXXXXXXX 'SQLServer view.
    'Need to loop through to build the GUID byte array in the Access storage
    'format since the first eight bytes are reversed.
    For i = 0 To UBound(sGuid)
        For j = sGuid(i) To OffSet Step -1
            strGUID = strGUID & Format$(Hex$(bytArray(j)), "00")
        Next j
        OffSet = sGuid(i) + 1
    Next i
    
    For i = 8 To 15
        strGUID = strGUID & Format$(Hex$(bytArray(i)), "00")
    Next i
    
    ByteArray2GUID = "{" & strGUID & "}"

End Function


Function GUID2ByteArray(ByVal strGUID As String) As Byte()

Dim i As Integer
Dim j As Integer
Dim sPos As Integer
Dim OffSet As Integer
Dim sGuid(0 To 2) As Byte
Dim bytArray() As Byte

    ReDim bytArray(0 To 15) As Byte

    sGuid(0) = 7
    sGuid(1) = 11
    sGuid(2) = 15
    
    OffSet = 0
    sPos = 0
    
    'AABBCCDD-AABB-CCDD-XXXX-XXXXXXXXXXXX 'Access view.
    'DDCCBBAA-BBAA-DDCC-XXXX-XXXXXXXXXXXX 'SQLServer view.
    'Need to loop through to build the GUID byte array in the Access storage
    'format since the first eight bytes are reversed.
    For i = 0 To UBound(sGuid)
        For j = sGuid(i) To (OffSet + 1) Step -2
            bytArray(sPos) = "&H" & Mid$(strGUID, j, 2)
            sPos = sPos + 1
        Next j
        OffSet = sGuid(i)
    Next i

    For i = 17 To 31 Step 2
        bytArray(sPos) = "&H" & Mid$(strGUID, i, 2)
        sPos = sPos + 1
    Next i
    
    GUID2ByteArray = bytArray()

End Function


Function FilterGUID(ByRef strGUIDtmp As String) As String

    strGUIDtmp = Replace(strGUIDtmp, "-", "", 1, Len(strGUIDtmp))
    strGUIDtmp = Replace(strGUIDtmp, "}", "", 1, Len(strGUIDtmp))
    strGUIDtmp = Replace(strGUIDtmp, "{", "", 1, Len(strGUIDtmp))
    
    FilterGUID = strGUIDtmp

End Function


Function CreateGUID() As String

'Create a GUID.
Dim rc As Long
Dim bytGUID() As Byte
Dim strGUID1 As String
Dim strGUID2 As String
Dim strGUID3 As String
Dim strGUID As String
Dim i As Integer

    rc = CoCreateGuid(retGUID)
    
    If rc = 0 Then
        strGUID1 = Right$(String(8, "0") & Hex$(retGUID.Data1), 8)
        strGUID2 = Right$(String(4, "0") & Hex$(retGUID.Data2), 4)
        strGUID3 = Right$(String(4, "0") & Hex$(retGUID.Data3), 4)
    
        strGUID = "{" & strGUID1 & "-" & strGUID2 & "-" & strGUID3 & "-"
        strGUID1 = ""
        
        For i = 0 To 7
            strGUID1 = strGUID1 & Right$("00" & Hex$(retGUID.Data4(i)), 2)
        Next i
        CreateGUID = strGUID & Mid$(strGUID1, 1, 4) & "-" & Mid$(strGUID1, 5) & "}"
    Else
        CreateGUID = "{00000000-0000-0000-0000-000000000000}"
    End If

End Function


Public Function RemoveFromStr(szSource As String, szRemove As String) As String
Dim lOfs As Long
Dim szDest As String

   szDest = szSource
   
   lOfs = InStr(1, szDest, szRemove)
   Do While lOfs > 0
      If lOfs > 0 Then
         If lOfs > 1 Then
            szDest = Left$(szDest, lOfs - 1) & Mid$(szDest, lOfs + 1)
         Else
            szDest = Mid$(szDest, lOfs + 1)
         End If
      End If
      lOfs = InStr(1, szDest, szRemove)
   Loop

   RemoveFromStr = szDest
End Function
