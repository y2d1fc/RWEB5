Attribute VB_Name = "modMain"
Option Explicit

Public sDBPath As String            ' Sets path to the Reports Directory ( & well.mdb, previously)
Public sLocalPath As String

Public g_CU As PDSIUOM.uom
Public g_Conn As ADODB.Connection

Public g_ConnectionString As String

Public g_WellID As String
Public g_UnitStr As String
Public g_HoleID As String
Public g_UserID As String
Public g_AllowREXAccess As Boolean
Public g_UserSet As String
Public g_RWEB_Path As String
Public g_ParentHoles() As Variant     ' Array to make Parent hole data visible in a sidetrack well
Public g_ElevationCode As String
Public g_blnIsReadOnly As Boolean
Public g_SavedTemplateName As String


Public Enum WizStateConstants
   wzNoState = 0
   wzCancel
   wzFinish
   wzBack
   wzNext
End Enum


Type typGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Dim retGUID As typGUID
Declare Function CoCreateGuid Lib "OLE32.DLL" (retGUID As typGUID) As Long

Const VER_PLATFORM_WIN32s = 0               'Win32s on Windows 3.1
Const VER_PLATFORM_WIN32_WINDOWS = 1        'Win32 on Windows 95
Const VER_PLATFORM_WIN32_NT = 2             'Win32 on Windows NT

Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformId As Long
    szCSDVersion As String * 128
End Type
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" _
    (lpVersionInformation As OSVERSIONINFO) As Long

' Declare for Registry functions
Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004
Const HKEY_CURRENT_CONFIG = &H80000005
Const HKEY_DYN_DATA = &H80000006

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValue Lib "advapi32.dll" Alias "RegQueryValueA" (ByVal hKey As Long, ByVal lpSubKey As String, _
    ByVal lpValue As String, lpcbValue As Long) As Long

' Note that if you declare lpData as String, then it is necessary to pass it
' with ByVal
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias _
    "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, _
    ByVal lpReserved As Long, lpType As Long, lpData As Any, _
    lpcbData As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, _
    ByVal cbName As Long) As Long
Private Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, _
    lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, _
    ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function GetComputerName Lib "kernel32" Alias _
    "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Private Declare Function WNetGetConnection Lib "mpr.dll" Alias _
    "WNetGetConnectionA" (ByVal lpszLocalName As String, _
    ByVal lpszRemoteName As String, cbRemoteName As Long) As Long


Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
                                (ByVal hwnd As Long, ByVal lpOperation As String, _
                                ByVal lpFile As String, ByVal lpParameters As String, _
                                ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Const SW_SHOWNORMAL = 1




Public Declare Function GetSaveFileName Lib "comdlg32.dll" Alias "GetSaveFileNameA" (pOpenfilename As OPENFILENAME) As Long

Private Type OPENFILENAME
   lStructSize As Long
   hwndOwner As Long
   hInstance As Long
   lpstrFilter As String
   lpstrCustomFilter As String
   nMaxCustFilter As Long
   nFilterIndex As Long
   lpstrFile As String
   nMaxFile As Long
   lpstrFileTitle As String
   nMaxFileTitle As Long
   lpstrInitialDir As String
   lpstrTitle As String
   flags As Long
   nFileOffset As Integer
   nFileExtension As Integer
   lpstrDefExt As String
   lCustData As Long
   lpfnHook As Long
   lpTemplateName As String
End Type

Public Const OFN_ALLOWMULTISELECT As Long = &H200
Public Const OFN_CREATEPROMPT As Long = &H2000
Public Const OFN_ENABLEHOOK As Long = &H20
Public Const OFN_ENABLETEMPLATE As Long = &H40
Public Const OFN_ENABLETEMPLATEHANDLE As Long = &H80
Public Const OFN_EXPLORER As Long = &H80000
Public Const OFN_EXTENSIONDIFFERENT As Long = &H400
Public Const OFN_FILEMUSTEXIST As Long = &H1000
Public Const OFN_HIDEREADONLY As Long = &H4
Public Const OFN_LONGNAMES As Long = &H200000
Public Const OFN_NOCHANGEDIR As Long = &H8
Public Const OFN_NODEREFERENCELINKS As Long = &H100000
Public Const OFN_NOLONGNAMES As Long = &H40000
Public Const OFN_NONETWORKBUTTON As Long = &H20000
Public Const OFN_NOREADONLYRETURN As Long = &H8000& '*see comments
Public Const OFN_NOTESTFILECREATE As Long = &H10000
Public Const OFN_NOVALIDATE As Long = &H100
Public Const OFN_OVERWRITEPROMPT As Long = &H2
Public Const OFN_PATHMUSTEXIST As Long = &H800
Public Const OFN_READONLY As Long = &H1
Public Const OFN_SHAREAWARE As Long = &H4000
Public Const OFN_SHAREFALLTHROUGH As Long = 2
Public Const OFN_SHAREWARN As Long = 0
Public Const OFN_SHARENOWARN As Long = 1
Public Const OFN_SHOWHELP As Long = &H10
Public Const OFS_MAXPATHNAME As Long = 260

'OFS_FILE_OPEN_FLAGS and OFS_FILE_SAVE_FLAGS below
'are mine to save long statements; they're not
'a standard Win32 type.
Public Const OFS_FILE_OPEN_FLAGS = OFN_EXPLORER _
             Or OFN_LONGNAMES _
             Or OFN_CREATEPROMPT _
             Or OFN_NODEREFERENCELINKS

Public Const OFS_FILE_SAVE_FLAGS = OFN_EXPLORER _
             Or OFN_LONGNAMES _
             Or OFN_OVERWRITEPROMPT _
             Or OFN_HIDEREADONLY

Private lNavErrNo As Long
Private sNavErrSrc As String
Private sNavErrDesc As String
Private sNavErrHelpFile As String
Private lNavErrCtx As Long
Private oREX As Object

Public oImagesBag As PropertyBag
Public sNavText As String

Public sRepFile As String
Public strStyleList() As String
Public Const MAX_NODE_LEVEL As Byte = 9


#If EarlyBind Then
   Public vbWord As Word.Application 'Object
   Dim vbDoc As Word.Document
   Public vbTOC As Word.TableOfContents
   Public vbTOF As Word.TableOfFigures
#Else
   Public vbWord As Object
   Dim vbDoc As Object
   Public vbTOC As Object
   Public vbTOF As Object
#End If


#If EarlyBind Then
#Else
   'WdBreakType
   Public Const wdSectionBreakNextPage = 2
   
   'WdParagraphAlignment
   Public Const wdAlignParagraphRight = 2
   Public Const wdAlignParagraphCenter = 1
   Public Const wdAlignParagraphLeft = 0
   
   'WdFrameSizeRule
   Public Const wdFrameExact = 2
   Public Const wdFrameAuto = 0
   
   'WdBorderType
   Public Const wdBorderTop = -1
   Public Const wdBorderBottom = -3
   Public Const wdBorderLeft = -2
   Public Const wdBorderRight = -4
   
   'WdRelativeHorizontalPosition
   Public Const wdRelativeHorizontalPositionMargin = 0
   
   'WdRelativeVerticalPosition
   Public Const wdRelativeVerticalPositionParagraph = 2
   
   'WdFramePosition
   Public Const wdFrameRight = -999996
   
   'WdTabAlignment
   Public Const wdAlignTabBar = 4
   Public Const wdAlignTabCenter = 1
   Public Const wdAlignTabDecimal = 3
   Public Const wdAlignTabLeft = 0
   Public Const wdAlignTabList = 6
   Public Const wdAlignTabRight = 2
   
   'WdHeaderFooterIndex
   Public Const wdHeaderFooterPrimary = 1
   
   'WdLineStyle
   Public Const wdLineStyleSingle = 1
   
   'WdLineWidth
   Public Const wdLineWidth100pt = 8
   Public Const wdLineWidth050pt = 4
   Public Const wdLineWidth025pt = 2
   
   'WdCaptionLabelID
   Public Const wdCaptionFigure = -1
   
   'WdCaptionPosition
   Public Const wdCaptionPositionBelow = 1
   
   'WdOrientation
   Public Const wdOrientLandscape = 1
   Public Const wdOrientPortrait = 0
   
   'WdColorIndex
   Public Const wdWhite = 8
   Public Const wdTeal = 10
   
   'WdFieldType
   Public Const wdFieldNumPages = 26   '(&H1A)
   Public Const wdFieldPage = 33       '(&H21)
   
#End If

Public Function InstantiateREXObject(ByVal RWebConnection As String, ByVal UserID As String, ByVal UnitStr As String, ByVal HoleID As String) As Object
  If oREX Is Nothing Then
    Dim UnitType As Integer
    Select Case UnitStr
      Case "ImperialUnits_Id": UnitType = 0
      Case "MetricUnits_Id": UnitType = 1
      Case "API_Units_Id": UnitType = 2
      Case "CustomUnits_Id": UnitType = 3
      Case Else
         UnitType = 1
    End Select
  
    Set oREX = CreateObject("PDSIQry.QueryExport")
    oREX.Init RWebConnection, RWebConnection, UserID, UnitType, HoleID 'sProjectID 'WellID
  End If
  
  Set InstantiateREXObject = oREX
End Function

'Public Function SqlChar(ByVal sTxt As String) As String
'   SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
'End Function

'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlChar(ByVal sTxt As String) As String
    
   If g_Conn.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
         SqlChar = sTxt
      Else
         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
      End If
   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
   End If
End Function


'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlReportChar(ByVal sTxt As String) As String
'   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
'      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
'        sTxt = Replace(sTxt, "{", "")
'        SqlReportChar = "'" & Replace(sTxt, "}", "") & "'"
'      Else
'         SqlReportChar = "'" & Replace(sTxt, "'", "''") & "'"
'      End If
'   Else
      SqlReportChar = "'" & Replace(sTxt, "'", "''") & "'"
'   End If
End Function
Public Function CountFileMatch(sPathMatch As String) As Long
Dim lCount As Long
Dim sFile As String

   On Error GoTo err_handler
   
   sPathMatch = Replace(sPathMatch, "\\", "\")  'remove double '//'
   If Left(sPathMatch, 1) = "\" Then sPathMatch = "\" & sPathMatch

   lCount = 0
   sFile = Dir(sPathMatch)
   If UCase(sFile) = "DGR_RWEB.DOT" Then
      sFile = Dir()  'try again
   End If
   
   If sFile <> "" Then
      Do While sFile <> ""
         lCount = lCount + 1
         sFile = Dir()
         If UCase(sFile) = "DGR_RWEB.DOT" Then
            sFile = Dir()  'try again
         End If
      Loop
   End If
   
exit_function:
   CountFileMatch = lCount
   Exit Function
   
err_handler:
   Resume exit_function
   Resume Next
End Function

'Format a GUID value for SQL Server by
'enclosing in single quotes (') and removing
'any leading & trailing braces {}
Public Function SqlGUID(ByVal sTxt As String) As String
    If g_Conn.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
        SqlGUID = sTxt
    ElseIf InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
        SqlGUID = sTxt
    Else
        sTxt = Replace(sTxt, "{", "")
        SqlGUID = "'" & Replace(sTxt, "}", "") & "'"
    End If
End Function

Public Function FormatExportText(ByVal sTxt As String) As String
   FormatExportText = Chr$(34) & Replace(sTxt, Chr$(34), String(2, Chr$(34))) & Chr$(34)
End Function


Public Sub RWEB_Open()
   If (g_Conn Is Nothing) Then
      Set g_Conn = New ADODB.Connection
      g_Conn.ConnectionString = g_ConnectionString
   End If
   
   If g_Conn.State <> adStateOpen Then
      g_Conn.Open g_ConnectionString
   End If
   
End Sub


Public Sub RWEB_Close()
   If Not (g_Conn Is Nothing) Then
      If g_Conn.State <> adStateClosed Then
         g_Conn.Close
      End If
   End If
End Sub


Public Function GetSaveFile() As Long
Dim SaveFile As OPENFILENAME
Dim lReturn As Long
Dim sFilter As String

   With SaveFile
      .lStructSize = Len(SaveFile)
      'OpenFile.hwndOwner = Me.hWnd
      .hInstance = App.hInstance
      sFilter = "Text Files (*.txt,*.csv)" & vbNullChar & "*.txt;*.csv" & vbNullChar & vbNullChar
      .lpstrFilter = sFilter
      .nFilterIndex = 1
      .lpstrDefExt = "txt" & vbNullChar & vbNullChar
      .lpstrFile = String(257, 0)
      .nMaxFile = Len(SaveFile.lpstrFile) - 1
      .lpstrFileTitle = SaveFile.lpstrFile
      .nMaxFileTitle = SaveFile.nMaxFile
      'OpenFile.lpstrInitialDir = "C:\"
      .lpstrTitle = "Save Export Data File As"
      .flags = OFS_FILE_SAVE_FLAGS
   End With
   
   lReturn = GetSaveFileName(SaveFile)
   
   If lReturn = 0 Then
      MsgBox "The User pressed the Cancel Button"
   Else
      MsgBox "The user Chose " & Trim(SaveFile.lpstrFile)
   End If
End Function

Public Function FileExist(pathName As String) As Boolean
Dim fn As Integer
    
    On Error Resume Next
    fn = FreeFile
    Err.number = 0
    Open pathName For Input As fn
    If Err.number = 53 Then
        FileExist = False
        Err.number = 0
    Else
        FileExist = True
        Err.number = 0
    End If
    Close fn
    On Error GoTo 0
    
End Function

Public Sub ReleaseObject(obj)
   If Not (obj Is Nothing) Then
      Set obj = Nothing
   End If
End Sub



Function ByteArray2GUID(bytArray() As Byte) As String

Dim i As Integer
Dim j As Integer
Dim strGUID As String
Dim OffSet As Integer
Dim sGUID(0 To 2) As Byte

    sGUID(0) = 3
    sGUID(1) = 5
    sGUID(2) = 7
    
    OffSet = 0
    strGUID = ""
    
    'AABBCCDD-AABB-CCDD-XXXX-XXXXXXXXXXXX 'Access view.
    'DDCCBBAA-BBAA-DDCC-XXXX-XXXXXXXXXXXX 'SQLServer view.
    'Need to loop through to build the GUID byte array in the Access storage
    'format since the first eight bytes are reversed.
    For i = 0 To UBound(sGUID)
        For j = sGUID(i) To OffSet Step -1
            strGUID = strGUID & Format$(Hex$(bytArray(j)), "00")
        Next j
        OffSet = sGUID(i) + 1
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
Dim sGUID(0 To 2) As Byte
Dim bytArray() As Byte

    ReDim bytArray(0 To 15) As Byte

    sGUID(0) = 7
    sGUID(1) = 11
    sGUID(2) = 15
    
    OffSet = 0
    sPos = 0
    
    'AABBCCDD-AABB-CCDD-XXXX-XXXXXXXXXXXX 'Access view.
    'DDCCBBAA-BBAA-DDCC-XXXX-XXXXXXXXXXXX 'SQLServer view.
    'Need to loop through to build the GUID byte array in the Access storage
    'format since the first eight bytes are reversed.
    For i = 0 To UBound(sGUID)
        For j = sGUID(i) To (OffSet + 1) Step -2
            bytArray(sPos) = "&H" & Mid$(strGUID, j, 2)
            sPos = sPos + 1
        Next j
        OffSet = sGUID(i)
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


Sub NavDeleteForeignKey(ByVal sTableName As String, ByVal RefColVal As String, Optional ByVal iLevel = 0, Optional ByVal bNoDel = True, Optional ByVal bDelMe = True) ', ByVal sRootKey As String)
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim sDelTxt As String
Dim iFieldType As Long

    On Error GoTo err_handler
    
    If iLevel = 0 Then
        lNavErrNo = 0
        sNavErrSrc = ""
        sNavErrDesc = ""
        sNavErrHelpFile = ""
        lNavErrCtx = 0
    End If
    
    RWEB_Open
    
    sSQL = "SELECT pt.name,fkt.name,ptc.name,fktc.name " _
        & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
        & " WHERE pt.id = fk.rkeyid " _
        & " AND fkt.id=fk.fkeyid " _
        & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
        & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
        & " AND pt.name = " & SqlChar(sTableName)

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    
    Do While Not rs.EOF
        
        FKTable = rs.Fields(1).Value
        FKCol = rs.Fields(3).Value
        
        If RefColVal <> "" Then
        
            sSQL = "SELECT c.Name,c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(FKTable) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).Value
                iFieldType = rsData.Fields(1).Value
                
                sSQL = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sSQL = sSQL & SqlChar(RefColVal)
                Else
                    sSQL = sSQL & RefColVal
                End If
                
                Set rsData = New ADODB.Recordset
                rsData.CursorLocation = adUseClient
                rsData.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
                Set rsData.ActiveConnection = Nothing
                Do While Not rsData.EOF
                    
                    NavDeleteForeignKey FKTable, rsData.Fields(0).Value, iLevel + 1, bNoDel, bDelMe ', sItemKey
                    
                    sDelTxt = "DELETE FROM " & FKTable & " WHERE " & sKeyField & "="
                    If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                        sDelTxt = sDelTxt & SqlChar(rsData.Fields(0).Value)
                    Else
                        sDelTxt = sDelTxt & rsData.Fields(0).Value
                    End If
                    
                    If bNoDel = 1 Then
                        sNavText = sNavText & vbCrLf & sDelTxt
                    Else
                        g_Conn.Execute sDelTxt
                    End If
                    
                    rsData.MoveNext
                Loop
            End If
        
        End If

        rs.MoveNext
    Loop
    
    If iLevel = 0 Then
        If bDelMe = True Then
            sSQL = "SELECT c.Name, c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(sTableName) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).Value
                iFieldType = rsData.Fields(1).Value
                sDelTxt = "DELETE FROM " & sTableName & " WHERE " & sKeyField & "="
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sDelTxt = sDelTxt & SqlChar(RefColVal)
                Else
                    sDelTxt = sDelTxt & RefColVal
                End If
                If bNoDel = 1 Then
                    sNavText = sNavText & vbCrLf & sDelTxt
                Else
                    g_Conn.Execute sDelTxt
                End If
            End If
        End If
    End If
    
    If Not (rs Is Nothing) Then
        Set rs = Nothing
    End If
    
exit_sub:
    ReleaseObject rsData
    ReleaseObject rs
    Exit Sub

err_handler:
    lNavErrNo = Err.number
    sNavErrSrc = Err.Source
    sNavErrDesc = Err.Description
    sNavErrHelpFile = Err.HelpFile
    lNavErrCtx = Err.HelpContext

    ReleaseObject rsData
    ReleaseObject rs
    If iLevel = 0 Then
        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
    End If
    Resume exit_sub

End Sub


Public Sub UpdateParentHoles()

Dim iHoles As Long, i As Long
Dim sSQL As String
Dim rs_RelatedHoles As ADODB.Recordset
Dim cu As PDSIUOM.uom
Dim fld As ADODB.Field
    
    On Error GoTo err_handler

    Set cu = New PDSIUOM.uom
    cu.ConnectionString = g_Conn.ConnectionString
    cu.Load cu.ConnectionString, g_UnitStr

    'build array to be used for creating parent hole filter
    'ShowStatus ("Looking for related holes...")
    iHoles = 0
    
    ReDim g_ParentHoles(1 To 5, iHoles)
    
    sSQL = "SELECT HoleID, ParentHoleID, ko_depth, td_drillermd, WellType From tblSideTrack"
    Set rs_RelatedHoles = New ADODB.Recordset
    RWEB_Open
    rs_RelatedHoles.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_RelatedHoles.ActiveConnection = Nothing
    RWEB_Close
    
    If rs_RelatedHoles.RecordCount > 0 Then
        rs_RelatedHoles.MoveFirst
        If InStr(1, UCase(g_Conn.Properties("Data Provider")), "ORA") > 0 Then
            rs_RelatedHoles.Find "HoleId =" & SqlGUID(g_HoleID)
        Else
            rs_RelatedHoles.Find "HoleId =" & SqlChar(g_HoleID)
        End If
        
        Do While True
            If rs_RelatedHoles.EOF Then Exit Do
            
            If Not IsNull(rs_RelatedHoles.Fields("ParentHoleID").Value) Then
                iHoles = iHoles + 1
                
                ReDim Preserve g_ParentHoles(1 To 5, iHoles)
                g_ParentHoles(1, iHoles) = rs_RelatedHoles.Fields("ParentHoleID").Value & ""
                Set fld = rs_RelatedHoles.Fields("KO_Depth")
                g_ParentHoles(2, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.Value)
                g_ParentHoles(3, iHoles) = rs_RelatedHoles.Fields("HoleID").Value
                Set fld = rs_RelatedHoles.Fields("td_drillermd")
                g_ParentHoles(4, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.Value)
                g_ParentHoles(5, iHoles) = rs_RelatedHoles.Fields("WellType").Value
            '   Debug.Print iHoles; ParentHoles(1, iHoles); ParentHoles(2, iHoles); _
                  ParentHoles(3, iHoles); ParentHoles(5, iHoles)
                rs_RelatedHoles.MoveFirst
                rs_RelatedHoles.Find "HoleID = " & SqlChar(g_ParentHoles(1, iHoles))
                
                If rs_RelatedHoles.EOF Then Exit Do
            Else
                  Exit Do
            End If
        Loop
        rs_RelatedHoles.Close
    End If
    
exit_sub:
   ReleaseObject rs_RelatedHoles
   ReleaseObject fld
   ReleaseObject cu
    Exit Sub
    
err_handler:
    'LogError Err.Number, Err.Description, "Main.UpdateParentHoles"
    MsgBox "Error occurred: " & Err.number & vbCrLf & vbCrLf & Err.Description ', "Main.UpdateParentHoles"
    Resume Next 'exit_sub
    
End Sub


Public Sub GetWellElevationCode(ByVal szWellID As String)
Dim oRS As ADODB.Recordset
Dim sSQL As String

   On Error GoTo exit_sub
   
   g_ElevationCode = "SS"
   sSQL = "SELECT Elevation_Code "
   sSQL = sSQL & " FROM Well_Table, LU_Well_Elevations"
   sSQL = sSQL & " WHERE Well_Table.WEAuto = LU_Well_Elevations.WEAuto"
   sSQL = sSQL & " AND Seq=" & SqlChar(szWellID)
   Set oRS = New ADODB.Recordset
   RWEB_Open
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         If Not IsNull(oRS.Fields("Elevation_Code").Value) Then
            g_ElevationCode = oRS.Fields("Elevation_Code").Value
         End If
      End If
   End If
   ReleaseObject oRS
   
exit_sub:
   ReleaseObject oRS
   RWEB_Close
End Sub


Public Function GetUNCName(OldPathName As String, newPathName As String) As Boolean
' Converts a reference to a file in the standard Windows
' format (e.g. "H:\ServerDir\Filename.ext") in the corresponding UNC
' format (e.g. "\\ServerName\ExportedDir\ServerDir\FileName.txt")
'
' It turns to be very useful when a program running on a workstation
' has to pass a file reference to another app running on another workstation
' or when the file reference should be stored in a database for use from
' every application on the network.
'
'0 on success
'1, 2, 4 -  Given Path is not a network drive or is not a shared local drive.
'

    Dim os As OSVERSIONINFO
    
    ' determine if we're running under Windows 9x or NT
    os.dwOSVersionInfoSize = Len(os)
    GetVersionEx os
    
    If (os.dwPlatformId = VER_PLATFORM_WIN32_WINDOWS) Then
        ' runnning under Windows 9x
        GetUNCName = GetUNCName95(OldPathName, newPathName)
    ElseIf (os.dwPlatformId = VER_PLATFORM_WIN32_NT) Then
        ' running under Windows NT
        GetUNCName = GetUNCNameNT(OldPathName, newPathName)
    End If
        
End Function

' Private function that does the work under Windows 95

Private Function GetUNCName95(OldPathName As String, newPathName As String) As Boolean
    Dim hKey As Long
    Dim hKey2 As Long
    Dim exitFlag As Boolean
    Dim i As Double
    Dim errcode As Long
    Dim rootKey As String
    Dim Key As String
    Dim computerName As String
    Dim lComputerName As Long
    Dim UNCName As String
    Dim lenUNC As Long
    
    GetUNCName95 = False
    
    ' First of all, verify whether the disk is networked
    If Mid(OldPathName, 2, 1) = ":" Then
        UNCName = String$(260, 0)
        lenUNC = 260
    
        errcode = WNetGetConnection(Left(OldPathName, 2), UNCName, lenUNC)

        If errcode = 0 Then
            UNCName = Trim(Left$(UNCName, InStr(UNCName, vbNullChar) - 1))
            newPathName = UNCName & Mid(OldPathName, 3)
            GetUNCName95 = True
            Exit Function
        End If
    End If
    
    ' Else, scan the registry looking for shared resources (Win9x version)
    computerName = String$(255, 0)
    lComputerName = Len(computerName)
    errcode = GetComputerName(computerName, lComputerName)
    If errcode <> 1 Then
        'Unable to find computer network name or networked drive path
        Exit Function
    End If
    
    
    computerName = Trim(Left$(computerName, InStr(computerName, _
        vbNullChar) - 1))
    rootKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Network\Lanman"
    errcode = RegOpenKey(HKEY_LOCAL_MACHINE, rootKey, hKey)
    If errcode <> 0 Then
        'Unable to find any shares to build UNC path up
        Exit Function
    End If
    
    i = 0
    Do Until exitFlag
        Dim szValue As String
        Dim szValueName As String
        Dim cchValueName As Long
        Dim szResourceName As String
        Dim cchResourceName As Long
        Dim dwValueType As Long
        Dim dwValueSize As Long
        Dim exitw As Boolean
        Dim Path As String
        Dim j As Double
        
        szResourceName = String(1024, 0)
        cchResourceName = Len(szResourceName)
        
        ' loop on all shared resources
        errcode = RegEnumKey(hKey, i, szResourceName, cchResourceName)
                                           
        If errcode <> 0 Then
            'Not the correct share
            exitFlag = True
        Else
            ' for each shared resource, read the value looking for PATH
            szResourceName = Trim(Left$(szResourceName, InStr(szResourceName, _
                vbNullChar) - 1))
            Key = rootKey & "\" & szResourceName
            RegOpenKey HKEY_LOCAL_MACHINE, Key, hKey2
            
            j = 0
            Do Until exitw
                szValue = String$(260, 0)
                dwValueSize = Len(szValue)
                szValueName = String(1024, 0)
                cchValueName = Len(szValueName)
        
                errcode = RegEnumValue(hKey2, j, szValueName, cchValueName, 0, _
                    dwValueType, szValue, dwValueSize)
                If errcode <> 0 Then
                    exitw = True
                Else
                    szValueName = Trim(Left$(szValueName, InStr(szValueName, _
                        vbNullChar) - 1))
                    If UCase(szValueName) = "PATH" Then
                        ' we found the path the corresponds to the shared
                        ' resource
                        Path = Trim(Left$(szValue, InStr(szValue, _
                            vbNullChar) - 1))
                        If UCase(Path) = UCase(Left(OldPathName, Len(Path))) Then
                            newPathName = "\\" & computerName & "\" & _
                                szResourceName & Mid$(OldPathName, Len(Path))
                            exitFlag = True
                        End If
                        exitw = True
                    End If
                End If
                j = j + 1
            Loop
            exitw = False
            RegCloseKey hKey2
        End If
        i = i + 1
    Loop
    
    RegCloseKey hKey
    
    'Given Path is not a network drive or is not a shared local drive.
    If newPathName <> "" Then GetUNCName95 = True
    
End Function

' Private function that does the work under Windows NT

Private Function GetUNCNameNT(OldPathName As String, newPathName As String) As Boolean
    Dim hKey As Long
    Dim hKey2 As Long
    Dim exitFlag As Boolean
    Dim i As Double
    Dim errcode As Long
    Dim rootKey As String
    Dim Key As String
    Dim computerName As String
    Dim lComputerName As Long
    Dim stPath As String
    Dim firstLoop As Boolean
    Dim Ret As Boolean

    GetUNCNameNT = False
    
    'first, verify whether the disk is connected to the network
    If Mid(OldPathName, 2, 1) = ":" Then
        Dim UNCName As String
        Dim lenUNC As Long
        
        UNCName = String$(520, 0)
        lenUNC = 520
        errcode = WNetGetConnection(Left(OldPathName, 2), UNCName, lenUNC)

        If errcode = 0 Then
            UNCName = Trim(Left$(UNCName, InStr(UNCName, vbNullChar) - 1))
            newPathName = UNCName & Mid(OldPathName, 3)
            GetUNCNameNT = True
            Exit Function
        End If
    End If
    
    'else, scan the registry looking for shared resources (NT version)
    computerName = String$(255, 0)
    lComputerName = Len(computerName)
    errcode = GetComputerName(computerName, lComputerName)
    If errcode <> 1 Then
        Exit Function
    End If
    
    computerName = Trim(Left$(computerName, InStr(computerName, _
        vbNullChar) - 1))
    rootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
    errcode = RegOpenKey(HKEY_LOCAL_MACHINE, rootKey, hKey)
    
    If errcode <> 0 Then
        Exit Function
    End If
    
    firstLoop = True
    
    Do Until exitFlag
        Dim szValue As String
        Dim szValueName As String
        Dim cchValueName As Long
        Dim dwValueType As Long
        Dim dwValueSize As Long
                
        szValueName = String(1024, 0)
        cchValueName = Len(szValueName)
        szValue = String$(500, 0)
        dwValueSize = Len(szValue)
        
        ' loop on "i" to access all shared DLLs
        ' szValueName will receive the key that identifies an element
        errcode = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, _
            dwValueType, szValue, dwValueSize)
        
        If errcode <> 0 Then
            If Not firstLoop Then
                exitFlag = True
            Else
                i = -1
                firstLoop = False
            End If
        Else
            stPath = GetPath(szValue)
            If firstLoop Then
                Ret = (UCase(stPath) = UCase(OldPathName))
                stPath = ""
            Else
                Ret = (UCase(stPath) = UCase(Left$(OldPathName, Len(stPath))))
                stPath = Mid$(OldPathName, IIf(Right(stPath, 1) = "\", Len(stPath), Len(stPath) + 1), Len(OldPathName))
            End If
            If Ret Then
                exitFlag = True
                szValueName = Left$(szValueName, cchValueName)
                newPathName = "\\" & computerName & "\" & szValueName & stPath
            End If
        End If
        i = i + 1
    Loop
    
    RegCloseKey hKey
    If newPathName <> "" Then GetUNCNameNT = True
End Function

' support routine

Private Function GetPath(st As String) As String
    Dim pos1 As Long, pos2 As Long, pos3 As Long
    Dim stPath As String

    pos1 = InStr(st, "Path")
    If pos1 > 0 Then
        pos2 = InStr(pos1, st, vbNullChar)
        stPath = Mid$(st, pos1, pos2 - pos1)
        pos3 = InStr(stPath, "=")
        If pos3 > 0 Then
            stPath = Mid$(stPath, pos3 + 1)
            GetPath = stPath
        End If
    End If
End Function

