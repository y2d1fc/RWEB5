VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEncryption"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' ##MODULE_SUMMARY This class deals with encryption of strings.
' ##MODULE_EXAMPLEINTRO None
' ##MODULE_REMARKS Although a very secure encryption was originally going to be
' ##MODULE_REMARKS implemented, it was decided that a smaller encryption was required
' ##MODULE_REMARKS which would not modify the database (therefore needed to be the
' ##MODULE_REMARKS same number of characters in length as the original string). It
' ##MODULE_REMARKS also needed to be reversible which limited the number of options available.


Option Explicit



' ##SUMMARY Encrypt or decrypt a text string without increasing the size.
' ##RETURNS Encrypted or decrypted string.
' ##REMARKS This function will return a very simple encryption of a text string. It would not
' ##REMARKS be considered secure under cryptography standards but serves the purpose of
' ##REMARKS obscuring the password without increasing/changing the number of characters
' ##REMARKS used. This is required due to difficulties in changing the database fields under
' ##REMARKS replication.
' ##REMARKS The function will encrypt a clear text string and return the result. It will also
' ##REMARKS decrypt an encrypted string (from this function) and return the clear text result.
' ##REMARKS
' ##REMARKS *************** About XOR *****************
' ##REMARKS A connective in logic known as the "exclusive or," or exclusive disjunction. It yields
' ##REMARKS true if exactly one (but not both) of two conditions is true.
' ##REMARKS Encrypting... PASSWORD --> ½¬¾¾º¢¿©
' ##REMARKS Char '80'   XOR 237 = 189
' ##REMARKS Char '65'   XOR 237 = 172
' ##REMARKS Char '83'   XOR 237 = 190
' ##REMARKS Char '83'   XOR 237 = 190
' ##REMARKS Char '87'   XOR 237 = 186
' ##REMARKS Char '79'   XOR 237 = 162
' ##REMARKS Char '82'   XOR 237 = 191
' ##REMARKS Char '68'   XOR 237 = 169
' ##REMARKS Because the type of Xor that we are using involves bitwise comparisons, any value
' ##REMARKS less than 128 for the key may be considered trivial to break. I have therefore chosen
' ##REMARKS the value of 237.
' ##EXAMPLEINTRO None
' ##PARAM strText Text string that contains the password to be encrypted/decrypted.
Public Function EncryptDecryptSameSize(ByVal strText As String) As String
'Dim strBuffer As String, lngCount As Long
   
    ' ## Return a string with the same number of spaces as there are characters in the password
'    strBuffer = Space$(Len(strText))
'    strBuffer = ""
'
'    ' ## Loop through each character individually
'    For lngCount = 1 To Len(strText)
'        'strBuffer = strBuffer & ChrW(AscW(Mid$(strText, lngCount, 1)) Xor 237)
'        Mid$(strBuffer, lngCount, 1) = Chr(Asc(Mid$(strText, lngCount, 1)) Xor 237)
'    Next lngCount
'
'    ' ## Return result
'    EncryptDecryptSameSize = strBuffer
    
    
'    Dim bytText() As Byte
'    'ReDim bytText(LenB(strText))
'    bytText = strText
'
'    Debug.Print "Start byte..."
'    Dim i As Integer
'    For i = 1 To UBound(bytText)
'        Debug.Print bytText(i)
'    Next i

    Dim lngCount As Long
    Dim bytText() As Byte
    bytText = strText

    'Create byte of array with same length
    Dim bytReturn() As Byte
    bytReturn = strText
    
    For lngCount = 0 To UBound(bytReturn)
        If lngCount Mod 2 = 0 Then
            bytReturn(lngCount) = bytText(lngCount) Xor 237
        Else
            bytReturn(lngCount) = bytText(lngCount) Xor 237
        End If
    Next lngCount

    'Return value
    EncryptDecryptSameSize = bytReturn
    
End Function


' ##SUMMARY Encrypts a given string using mixture and hexadecimal.
' ##RETURNS The encrypted string.
' ##REMARKS This is a simple encryption/obfuscation as an alternative to clear text.
' ##EXAMPLEINTRO None
' ##PARAM strText Text string to be encrypted.
Public Function Encrypt(ByVal strText As String) As String
    Dim strA As String
    Dim strB As String
    Dim strC() As String
    Dim strD As String
    Dim strFinal As String
    Dim intCount As Integer
    Dim intMax As Integer
    
    ' ## Reverse the text
    strA = StrReverse(strText)
    
    ' ## Sort out the maximum number of pairs
    intMax = Len(strA)
    
    ' ## If necessary add a buffer character to make the string even
    If intMax Mod 2 <> 0 Then
        intMax = intMax + 1
        strA = "~" & strA
    End If
    
    ' ## Redimension the array and populate
    ReDim strC(intMax / 2)
    For intCount = 1 To intMax / 2
        strC(intCount - 1) = Mid(strA, (intCount * 2) - 1, 2)
    Next
    
    ' ## Swap the pairs around (mix up)
    For intCount = 0 To UBound(strC) - 1
        If intCount Mod 2 = 0 Then
            strB = strB & strC(intCount)
        Else
            strB = strC(intCount) & strB
        End If
    Next
    
    ' ## Convert to hexadecimal
    strFinal = StrToHex(strB)
        
    ' ## Return the result
    Encrypt = strFinal
End Function


' ##SUMMARY Decrypts a given string using character mixing and hexadecimal.
' ##RETURNS The encrypted string.
' ##REMARKS This is the reverse of the Encrypt function.
' ##EXAMPLEINTRO None
' ##PARAM strText Text string to be decrypted.
Public Function Decrypt(ByVal strText As String) As String
    Dim strA As String
    Dim strB As String
    Dim strC() As String
    Dim strD As String
    Dim strFinal As String
    Dim intCount As Integer
    Dim intMax As Integer
    
    ' ## Convert from hexadecimal
    strA = HexToStr(strText)
    
    ' ## Sort out the maximum number of pairs
    intMax = Len(strA)
    
    ' ## Redimension the array and populate
    ReDim strC(intMax / 2)
    For intCount = 1 To intMax / 2
        strC(intCount - 1) = Mid(strA, (intCount * 2) - 1, 2)
    Next
    
    ' ## Swap the pairs around (resort)
    For intCount = 0 To (intMax / 2) - 1
        If intCount Mod 2 = 0 Then
            strB = strB & strC(intCount)
        Else
            strB = strC(intCount) & strB
        End If
    Next
    
    ' ## Strip off the added buffer character
    If Left(strB, 1) = "~" Then strB = Mid(2, strB)
     
    ' ## Reverse the text
    strFinal = StrReverse(strB)
        
    ' ## Return the result
    Decrypt = strFinal
End Function


' ##SUMMARY This function will convert a string to hexadecimal value.
' ##RETURNS The hexadecimal version of the string.
' ##REMARKS Hexadecimal is a Base16 character set ranging from 0-9 then A-F.
' ##EXAMPLEINTRO None
' ##PARAM strData Text string to be converted to hexadecimal value.
Public Function StrToHex(ByVal strData As String) As String
Dim strBuffer As String
Dim varTemp As Variant
Dim intCount As Integer

    ' ## Loop through all of the characters
    For intCount = 1 To Len(strData)
        varTemp = Hex(Asc(Mid(strData, intCount, 1)))
        If varTemp < 10 Then
            strBuffer = strBuffer & "0" & varTemp
        Else
            strBuffer = strBuffer & varTemp
        End If
    Next intCount
    
    ' ## Return the result
    StrToHex = strBuffer
End Function


' ##SUMMARY This function will convert a hexadecimal value to a string.
' ##RETURNS The string version of a hexadecimal value.
' ##REMARKS Hexadecimal is a Base16 character set ranging from 0-9 then A-F.
' ##EXAMPLEINTRO None
' ##PARAM strData Hexadecimal value to be converted to text string .
Public Function HexToStr(ByVal strData As String) As String
Dim strBuffer As String
Dim intCount As Integer

    strData = Trim(strData)
    If Len(strData) Mod 2 <> 0 Then 'this would catch false input
        HexToStr = vbNullString  'such as 776F3 <-- (well, maybe not false input, but it would cause an error)
    Else
        For intCount = 1 To Len(strData) Step 2
            strBuffer = strBuffer & Chr("&H" & Mid(strData, intCount, 2))
        Next intCount
        HexToStr = strBuffer
    End If
End Function



' ##SUMMARY Extract 5 numbers from the GUID
' ##RETURNS Text string of 5 characters
' ##REMARKS This will produce a shortened version of the GUID. Although not unique it will provide
' ##REMARKS a level of association that will make it awkward for the casual user to interchange
' ##REMARKS row permissions. An example of a GUID breakdown is displayed below.
' ##REMARKS 6E224CC4-765E-49A5-8EA4-04C75EACAE59
' ##REMARKS 6......4.........5.........7.......9
' ##REMARKS 64579
' ##EXAMPLEINTRO None
' ##PARAM strGUID Text string that contains a GUID.
Public Function GetShortGUID4Read(ByVal strGUID As String) As String
Dim strShort As String

    ' ## Strip out any braces
    If Left(strGUID, 1) = "{" Then strGUID = Mid(strGUID, 2)
    If Right(strGUID, 1) = "}" Then strGUID = Left(strGUID, Len(strGUID) - 1)
    
    ' ## Get short version of GUID
    strShort = Left(strGUID, 1)
    strShort = strShort & Mid(strGUID, 8, 1)
    strShort = strShort & Mid(strGUID, 18, 1)
    strShort = strShort & Mid(strGUID, 28, 1)
    strShort = strShort & Right(strGUID, 1)
    
    ' ## Return the result
    GetShortGUID4Read = strShort
End Function


' ##SUMMARY Extract 5 numbers from the GUID
' ##RETURNS Text string of 5 characters
' ##REMARKS This will produce a shortened version of the GUID. Although not unique it will provide
' ##REMARKS a level of association that will make it awkward for the casual user to interchange
' ##REMARKS row permissions. An example of a GUID breakdown is displayed below.
' ##REMARKS 6E224CC4-765E-49A5-8EA4-04C75EACAE59
' ##REMARKS 6......4.........5.........7.......9
' ##REMARKS 64579
' ##REMARKS
' ##REMARKS Note: The function GetShortGUID4Write and GetShortGUID4Read are very similar but
' ##REMARKS in order to avoid users simply copying and pasting across columns within the same
' ##REMARKS row of the database (thereby bypassing the permissions) using slightly different
' ##REMARKS character positions within the GUID makes the likelihood of getting an identical
' ##REMARKS match much more unlikely.
' ##EXAMPLEINTRO None
' ##PARAM strGUID Text string that contains a GUID.
Public Function GetShortGUID4Write(ByVal strGUID As String) As String
Dim strShort As String

     ' ## Strip out any braces
    If Left(strGUID, 1) = "{" Then strGUID = Mid(strGUID, 2)
    If Right(strGUID, 1) = "}" Then strGUID = Left(strGUID, Len(strGUID) - 1)
    
    ' ## Get short version of GUID
    strShort = strShort & Mid(strGUID, 2, 1)
    strShort = strShort & Mid(strGUID, 5, 1)
    strShort = strShort & Mid(strGUID, 13, 1)
    strShort = strShort & Mid(strGUID, 31, 1)
    strShort = strShort & Mid(strGUID, 32, 1)
    
    ' ## Return the result
    GetShortGUID4Write = strShort
End Function


' ##SUMMARY Compares a short GUID with a Full GUID to see if they match.
' ##RETURNS True if a match or False otherwise
' ##REMARKS The strType parameter determines which function to use when evaluating the
' ##REMARKS short form of the GUID.
' ##EXAMPLEINTRO If CheckGUIDMatch(strFullGUID, strShortGUID, strType) Then
' ##PARAM strFullGUID Text string that contains a GUID.
' ##PARAM strShortGUID Text string that contains a short form of a GUID. Typically 5 characters.
' ##PARAM strType Either "READ" or "WRITE" as a String.
Public Function CheckGUIDMatch(ByVal strFullGUID As String, ByVal strShortGUID As String, ByVal strType As String) As Boolean
Dim strGUIDA As String
Dim strGUIDB As String
Dim blnMatch As Boolean

    ' ## Initialize the result
    blnMatch = False
    
    ' ## Extract the two GUIDs for comparison
    Select Case strType
    Case "READ":  strGUIDA = GetShortGUID4Read(strFullGUID)
    Case "WRITE": strGUIDA = GetShortGUID4Write(strFullGUID)
    Case Else
        strGUIDA = ""
    End Select
    strGUIDB = strShortGUID
    
    ' ## Compare the two GUIDs
    If (strGUIDA = strGUIDB) And (strGUIDA <> "") Then blnMatch = True
    
    ' ## Return the result
    CheckGUIDMatch = blnMatch
End Function



' ##SUMMARY Produces a semi-dependant (on GUID) string for True or False
' ##RETURNS A text string which can be used to indicate True or False.
' ##REMARKS Rather than having a very obvious 1 or 0 in the database to indicate if a user
' ##REMARKS has read or write permissions, which can easily be modified by any user with
' ##REMARKS access to Enterprise Manager, this function helps to produce a value which
' ##REMARKS not only obfuscates the value but also prevents copying and pasting between
' ##REMARKS rows (and even columns within the same row) to bypass module security.
' ##REMARKS Rijndael encryption was originally going to be used but it was decided (by Pete) that the
' ##REMARKS footprint was too big and that a simpler (less secure) encryption/obfuscation method
' ##REMARKS should be used.
' ##EXAMPLEINTRO strRead = objEncrypt.EncryptBit(strModuleUserGUID, 1, "READ")
' ##PARAM strFullGUID Text string that contains a GUID.
' ##PARAM intBinary 1 (True) or 0 (False)
' ##PARAM strType Either "READ" or "WRITE" as a String.
Public Function EncryptBit(ByVal strFullGUID As String, ByVal intBinary As Integer, ByVal strType As String) As String
Dim strResult As String
Dim upperbound As Integer
Dim lowerbound As Integer
Dim intRandom As Integer
        
    ' ## Initialize the random generator seed.
    Randomize
    
    ' ## Extract the short form of the GUID
    Select Case strType
    Case "READ":  strResult = GetShortGUID4Read(strFullGUID)
    Case "WRITE": strResult = GetShortGUID4Write(strFullGUID)
    Case Else
        strResult = ""
    End Select
    
    ' ## Append the binary value flag as a random number.
    If intBinary = 1 Then
        ' ## 3 possible values for bit 1
        upperbound = 9
        lowerbound = 7
        intRandom = Int((upperbound - lowerbound + 1) * Rnd + lowerbound)
        If intRandom <> 1 Then intRandom = 9
        strResult = strResult & CStr(intRandom)
    Else
        ' ## 6 possible values for bit 0
        upperbound = 6
        lowerbound = 1
        intRandom = Int((upperbound - lowerbound + 1) * Rnd + lowerbound)
        strResult = strResult & CStr(intRandom)
    End If
    
    ' ## Encrypt the string
    strResult = Encrypt(strResult)
    
    ' ## Return the result
    EncryptBit = strResult
End Function



' ##SUMMARY Decrypts text strings created using the EncryptBit function.
' ##RETURNS A text string of "1" or "0".
' ##REMARKS None
' ##EXAMPLEINTRO strRead = objEncrypt.EncryptBit(strModuleUserGUID, 1, "READ")
' ##PARAM strFullGUID Text string that contains a GUID.
' ##PARAM strType Either "READ" or "WRITE" as a String.
' ##PARAM strText Text string to decrypt.
Public Function DecryptBit(ByVal strFullGUID As String, ByVal strType As String, ByVal strText As String) As String
Dim strResult As String
Dim strShortGUID As String

    ' ## Decrypt the string
    strResult = Decrypt(strText)
    
    If strResult <> "" Then
        ' ## Extract just the GUID portion
        strShortGUID = Left(strResult, Len(strResult) - 1)
        
        ' ## Compare the GUIDs
        If CheckGUIDMatch(strFullGUID, strShortGUID, strType) Then
            ' ## Extract the permission bit
            strResult = Right(strResult, 1)
            
            ' ## To ensure data integrity only return 1 or 0
            If strResult = "7" Or strResult = "8" Or strResult = "9" Then
                strResult = "1"
            Else
                strResult = "0"
            End If
        Else
            ' ## GUIDs don't match. Possible database tampering/hacking has occurred so deny access.
            strResult = "0"
        End If
    End If

    ' ## Return the result
    DecryptBit = strResult
End Function

'Abstract   : Calculates the checksum for a string
Public Function CalculateCheckSum(ByVal Value As String) As Long
    
    'Convert string to an array of byte
    Dim byteValues() As Byte
    byteValues = Trim$(Value)
        
    'Loop through all chars to get a checksum
    Dim CheckSum As Long
    Dim lngLength As Long
    lngLength = UBound(byteValues)
        
    Dim i As Long
    For i = 0 To lngLength - 1
        CheckSum = CheckSum + byteValues(i)
    Next i
    
    'return value
    CalculateCheckSum = CheckSum
    
End Function

