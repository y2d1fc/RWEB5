Attribute VB_Name = "modMain"
Option Explicit

Public g_CU As PDSIUOM.uom
Public g_Conn As ADODB.Connection

Public g_ConnectionString As String
Public g_UnitStr As String

Public g_WellID As String
Public g_WellName As String
Public g_HoleID As String
Public g_SurveyID As String
Public g_SurveyTypeID As String

Public g_UserSet As String
Public g_UserID As String
Public g_bWriteOK As Boolean
Public g_RWEB_Path As String
Public g_Report_Path As String
Public g_Sec_Level As Integer         ' controls access to different modules.
Public g_UserName As String

Public g_ReportName As String
Public g_RecordSelectionFormula As String
Public g_ReportCaption As String


Public Const General_User = 4              ' read-only access
Public Const Admin_User = 1                ' can set passwords but no other access
Public Const WellSite_User = 3             ' read and write, except reference and passwords
Public Const Ops_User = 2                  ' read and write, except passwords
Public Const Programmer = 99

Public Const ok = 0
Public Const NOTOK = 1
Public Const Cancel = -1

Public g_StdFuncs As StdFunctions


Global colSavedMNEM As Collection
Global colSavedUNIT As Collection
Global colSavedUNITMatch As Collection
Global colCurveMNEM As Collection
Global colCurveUNIT As Collection
Global colCurveAPI As Collection
Global colCurveDesc As Collection

Global colNames As Collection
Global colDesc As Collection
Global colFieldNames As Collection
Global colUnits As Collection

Global colMap As Collection

Global MaxRow As Long
Global MaxCol As Long

Declare Function GetTempPath Lib "Kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Declare Function GetTempFileName Lib "Kernel32" Alias "GetTempFileNameA" (ByVal lpszPath As String, ByVal lpPrefixString As String, ByVal wUnique As Long, ByVal lpTempFileName As String) As Long
Public Const BLOCK_SIZE = 16384

Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
                                (ByVal hWnd As Long, ByVal lpOperation As String, _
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


Public Const abs_Start = 1          ' Absolute Position of first record in ADO recordsets
                                    ' This constant is used by TrueDBGrid to reference recordsets
                                    ' in unbound extended mode.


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

Public Function SqlChar(ByVal sTxt As String) As String
   SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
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



Public Sub ReleaseObject(obj)
   If Not (obj Is Nothing) Then
      Set obj = Nothing
   End If
End Sub


Public Function MakeBookmark(Index As Long) As Variant

' This support function is used only by the tdbgrid
' support functions. It is not used directly by the
' unbound events. It is a good idea to create a
' MakeBookmark function such that all bookmarks can be
' created in the same way. Thus the method by which
' bookmarks are created is consistent and easy to
' modify. This function creates a bookmark when given
' an array row index.

' Since we have data stored in an array, we will just
' use the array index as our bookmark. We will convert

' it to a string first, using the CStr function.
     
    MakeBookmark = CStr(Index)
End Function


Public Sub LogError(ByVal err_no As Long, ByVal err_desc As String, ByVal module_name As String)
Dim sMsg As String
Dim objFSO As Scripting.FileSystemObject
Dim objTextStream As Scripting.TextStream

'StillToDo
   sMsg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
   MsgBox sMsg, vbOKOnly, "Unexpected Error"

On Error Resume Next
   Set objFSO = New Scripting.FileSystemObject
   Set objTextStream = objFSO.OpenTextFile(g_RWEB_Path & "Error.log", ForAppending, True)

   If Not (objTextStream Is Nothing) Then
      sMsg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
      objTextStream.WriteLine sMsg
   End If

   If Not (objTextStream Is Nothing) Then
      objTextStream.Close
   End If
   
   ReleaseObject objTextStream
   
   ReleaseObject objFSO
End Sub


Public Function GetRelativeBookmark(Bookmark As Variant, OffSet As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim Index As Long
    
' Compute the row index for the desired row
    Index = IndexFromBookmark(Bookmark, OffSet)

    If Index < abs_Start Or Index >= MaxRow + abs_Start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function


Public Function IndexFromBookmark(Bookmark As Variant, OffSet As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of

' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim Index As Long
    
    If IsNull(Bookmark) Then
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            Index = MaxRow + OffSet + abs_Start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + OffSet + abs_Start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If Index >= abs_Start And Index < MaxRow + abs_Start Then
       IndexFromBookmark = Index
    Else
       IndexFromBookmark = -9999
    End If
End Function


Private Sub WriteFromBinary(ByVal F As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data() As Byte, BytesRead As Long
    Do While FieldSize <> BytesRead
        If FieldSize - BytesRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            BytesRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            BytesRead = BytesRead + BLOCK_SIZE
        End If
        Put #F, , Data
    Loop
End Sub


Private Sub WriteFromUnsizedBinary(ByVal F As Long, fld As ADODB.Field)
Dim Data() As Byte, Temp As Variant
  
    Do
        Temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(Temp) Then Exit Do
        Data = Temp
        Put #F, , Data
    Loop While LenB(Temp) = BLOCK_SIZE
End Sub


Private Sub WriteFromText(ByVal F As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data As String, CharsRead As Long
  
    Do While FieldSize <> CharsRead
        If FieldSize - CharsRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            CharsRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            CharsRead = CharsRead + BLOCK_SIZE
        End If
        Put #F, , Data
    Loop
End Sub


Private Sub WriteFromUnsizedText(ByVal F As Long, fld As ADODB.Field)
Dim Data As String, Temp As Variant

    Do
        Temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(Temp) Then Exit Do
        Data = Temp
        Put #F, , Data
    Loop While Len(Temp) = BLOCK_SIZE
End Sub


Public Sub BlobToFile(fld As ADODB.Field, fName As String, Optional FieldSize As Long = -1, Optional Threshold As Long = 1048576)
'
' Assumes file does not exist
' Data cannot exceed approx. 2Gb in size
'
Dim F As Long, bData() As Byte, sData As String
    
    If fName = "" Then
        fName = CreateTempFile("STN")
    End If
    
    F = FreeFile
    Open fName For Binary As #F
    Select Case fld.Type
        Case adLongVarBinary
            If FieldSize = -1 Then   ' blob field is of unknown size
                WriteFromUnsizedBinary F, fld
            Else                     ' blob field is of known size
                If FieldSize > Threshold Then   ' very large actual data
                    WriteFromBinary F, fld, FieldSize
                Else                            ' smallish actual data
                    bData = fld.Value
                    Put #F, , bData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
        
        Case adLongVarChar, adLongVarWChar
            If FieldSize = -1 Then
                WriteFromUnsizedText F, fld
            Else
                If FieldSize > Threshold Then
                    WriteFromText F, fld, FieldSize
                Else
                    sData = fld.Value
                    Put #F, , sData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
    End Select
    Close #F
End Sub


Public Function CreateTempFile(sPrefix As String) As String
Dim sTmpPath As String * 512
Dim sTmpName As String * 576
Dim nRet As Long

    nRet = GetTempPath(512, sTmpPath)
    If (nRet > 0 And nRet < 512) Then
        nRet = GetTempFileName(sTmpPath, sPrefix, 0, sTmpName)
        If nRet <> 0 Then
            CreateTempFile = VBA.Left$(sTmpName, InStr(sTmpName, vbNullChar) - 1)
        End If
    End If
End Function


Public Function DetectLASFile(ByVal szFile As String) As Boolean
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean
Dim bInWell As Boolean

Dim sTxt As String
Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer


Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
'Dim frmLASSelect As frmLASLogSelect

Dim sMNEM As String
Dim sUNIT As String
Dim sAPI As String
Dim sDESC As String

Dim nElements As Long
Dim sParamKey As String
Dim sParamValue

Dim LASVersion As Single
Dim LASDelim As String
Dim dblStartDepth As Double
Dim dblStopDepth As Double
Dim dblStepValue As Double
Dim dblNullValue As Double

   On Error GoTo err_handler
   
   'ReDim CurveMNEM(0)
   'ReDim CurveUNIT(0)
   'ReDim CurveAPI(0)
   'ReDim CurveDesc(0)
   
   Set colCurveMNEM = New Collection
   Set colCurveUNIT = New Collection
   Set colCurveAPI = New Collection
   Set colCurveDesc = New Collection
   
   LASVersion = 0
   LASDelim = ""
   
   nElements = 0
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(szFile, ForReading)
   
'   If Not oTS.AtEndOfStream Then
'      sTxt = oTS.ReadLine
'   End If
   
   'First line should be ~Version
   'First section should be ~Version
   'Second section should be ~Well
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      If Trim$(sTxt) <> "" Then
         bInComment = (Left$(sTxt, 1) = "#")
         bInCommand = (Left$(sTxt, 1) = "~")
         
         If bInCommand Then
   
            If Left$(sTxt, 2) = "~A" Then    'Ascii Log Data Section
               bInAsciiLog = True
               bInVersion = False
               bInWell = False
               bInParameter = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~V" Then    'Version
               bInVersion = True
               bInWell = False
               bInAsciiLog = False
               bInParameter = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~W" Then    'Well
               bInWell = True
               bInVersion = False
               bInAsciiLog = False
               bInParameter = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~P" Then    'Parameters
               bInParameter = True
               bInVersion = False
               bInWell = False
               bInAsciiLog = False
               bInCurve = False
            ElseIf Left$(sTxt, 2) = "~C" Then    'Curve Information
               bInCurve = True
               bInVersion = False
               bInWell = False
               bInAsciiLog = False
               bInParameter = False
            Else
               bInCurve = False
               bInVersion = False
               bInWell = False
               bInAsciiLog = False
               bInParameter = False
            End If
         End If
      
         If Not bInCommand Then
            If bInComment Then
   '            Debug.Print sTxt
            End If
            
            If bInVersion Then
               If Not bInComment Then
   '               Debug.Print sTxt
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     'Remove trailing comment
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     Else
                        sParamValue = Trim$(sTxt)
                     End If
                     
                     'Remove leading Unit
                     iStart = 1
                     iOfs = InStr(iStart, sParamValue, " ")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sParamValue, iOfs))
                     End If
                     
                     If UCase(sParamKey) = "VERS" Then
                        On Error Resume Next
                        LASVersion = Val(sParamValue)
                        On Error GoTo 0
                     End If
                     
                     If UCase(sParamKey) = "DLM" Then
                        On Error Resume Next
                        LASDelim = sParamValue
                        On Error GoTo 0
                     End If
                  End If
               End If
            End If
            
            If bInWell And (Trim$(sTxt) <> "") Then 'And (Not bInComment) Then
   '            Debug.Print sTxt
               If Not bInComment Then
                  'Debug.Print sTxt
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     'Remove trailing comment
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     Else
                        sParamValue = Trim$(sTxt)
                     End If
                     
                     'Remove leading Unit
                     iStart = 1
                     iOfs = InStr(iStart, sParamValue, " ")
                     If iOfs > 0 Then
                        sParamValue = Trim$(Mid$(sParamValue, iOfs))
                     End If
                     
                     If UCase(sParamKey) = "STRT" Then
                        On Error Resume Next
                        dblStartDepth = Val(sParamValue)
                        g_StdFuncs.StartDepth = dblStartDepth
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "STOP" Then
                        On Error Resume Next
                        dblStopDepth = Val(sParamValue)
                        g_StdFuncs.StopDepth = dblStopDepth
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "STEP" Then
                        On Error Resume Next
                        dblStepValue = Val(sParamValue)
                        g_StdFuncs.StepValue = dblStepValue
                        On Error GoTo err_handler
                     End If
                     
                     If UCase(sParamKey) = "NULL" Then
                        On Error Resume Next
                        dblNullValue = Val(sParamValue)
                        g_StdFuncs.NullValue = dblNullValue
                        On Error GoTo err_handler
                     End If
                     
                  End If
               End If
            End If
            
            If bInParameter Then
               If Not bInComment Then
   '               Debug.Print sTxt
               End If
            End If
            
            If bInCurve Then
               If Not bInComment Then
   '               Debug.Print sTxt
                  
                  
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ".")
                     If iOfs > 0 Then
                        nElements = nElements + 1
                        
                        sMNEM = ""
                        sUNIT = ""
                        sAPI = ""
                        sDESC = ""
                        
                        'ReDim Preserve CurveMNEM(nElements)
                        'ReDim Preserve CurveUNIT(nElements)
                        'ReDim Preserve CurveAPI(nElements)
                        'ReDim Preserve CurveDesc(nElements)
                        
                        'CurveMNEM(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                        sMNEM = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                        sTxt = Mid$(sTxt, iOfs + 1)
                        
                        If Left$(sTxt, 1) <> "" Then
                           iStart = 1
                           iOfs = InStr(iStart, sTxt, " ")
                           If iOfs > 0 Then
                              'CurveUNIT(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                              sUNIT = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                              sTxt = Mid$(sTxt, iOfs + 1)
                           End If
                        End If
                        
                        iStart = 1
                        iOfs = InStr(iStart, sTxt, ":")
                        If iOfs > 0 Then
                           'CurveDesc(nElements) = Trim$(Mid$(sTxt, iOfs + 1))
                           sDESC = Trim$(Mid$(sTxt, iOfs + 1))
                        End If
                        
                        colCurveMNEM.Add sMNEM
                        colCurveUNIT.Add sUNIT
                        colCurveAPI.Add sAPI
                        colCurveDesc.Add sDESC
                        
                     End If
                  
               End If
            End If
            
            If bInAsciiLog Then
               Exit Do
            End If
         Else
   '         Debug.Print sTxt
         End If
      End If
   Loop

   If LASVersion = 2 Or LASVersion = 3 Then
'      If nElements > 0 Then
'
'         Set xLAS = New XArrayDB
'         xLAS.ReDim 0, nElements - 1, 0, 3
'
'         For iLoop = 1 To nElements
'            xLAS.Value(iLoop - 1, 0) = CurveMNEM(iLoop)
'            xLAS.Value(iLoop - 1, 1) = CurveUNIT(iLoop)
'            xLAS.Value(iLoop - 1, 2) = CurveAPI(iLoop)
'            xLAS.Value(iLoop - 1, 3) = CurveDesc(iLoop)
'         Next
'
'         dbgLASCurve.Array = xLAS
'         dbgLASCurve.Rebind
'
'         OKButton.Enabled = True
'      End If
      DetectLASFile = True
   Else
      'MsgBox "Unrecognized LAS file format.", vbCritical
      DetectLASFile = False
   End If
   
exit_function:
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, "modMain.DetectLASFile()"
   Resume exit_function

End Function


Public Sub InitGridCombo(dbGrid As Object)
Dim objColumn As TrueOleDBGrid80.Column
Dim viColumn As TrueOleDBGrid80.ValueItems
    
    With dbGrid
        .ColumnHeaders = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSizing = False
        
        .TabAction = dbgControlNavigation
        
        'Setup read-write security
        .AllowAddNew = False
        .AllowDelete = False 'bWriteOK
        .AllowUpdate = g_bWriteOK
        
        Do While .Columns.Count > 0 '1
            .Columns.Remove 0 '1
        Loop
        Set objColumn = .Columns.Add(.Columns.Count)
        
        objColumn.Visible = True
        objColumn.Locked = False 'Not .Visible
        objColumn.AllowSizing = False
        
        .Splits(0).ScrollBars = dbgNone
        .RowHeight = .Height - (Screen.TwipsPerPixelY * 3)
        .Columns(0).Width = .Width - (Screen.TwipsPerPixelX * 3)
        .RecordSelectors = False
        
        .Columns(0).DropDownList = True
        Set viColumn = .Columns(0).ValueItems
        
        viColumn.Presentation = dbgComboBox
        viColumn.Translate = True
        viColumn.MaxComboItems = 10
        viColumn.Clear
    
        .ScrollBars = dbgNone
    End With

End Sub

