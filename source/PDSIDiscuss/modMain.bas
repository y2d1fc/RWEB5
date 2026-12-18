Attribute VB_Name = "modMain"
Option Explicit

'Public g_CU As PDSIUOM.uom
Public g_Conn As ADODB.Connection

Public g_ConnectionString As String
Public g_UnitStr As String

Public g_WellID As String
Public g_HoleID As String
Public g_UserSet As String
Public g_UserID As String
Public g_bWriteOK As Boolean
Public g_RWEB_Path As String
Public g_Sec_Level As Integer         ' controls access to different modules.
Public g_UserName As String


Public Const General_User = 4              ' read-only access
Public Const Admin_User = 1                ' can set passwords but no other access
Public Const WellSite_User = 3             ' read and write, except reference and passwords
Public Const Ops_User = 2                  ' read and write, except passwords
Public Const Programmer = 99

Public Enum WizStateConstants
   wzNoState = 0
   wzCancel
   wzFinish
   wzBack
   wzNext
End Enum

Global MaxRow As Long
Global MaxCol As Long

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


Public Sub RWEB_Open(Optional TimeOutInSeconds As Integer = 30)
   If (g_Conn Is Nothing) Then
      Set g_Conn = New ADODB.Connection
      g_Conn.CommandTimeout = TimeOutInSeconds
      g_Conn.ConnectionString = g_ConnectionString
   End If
   
   If g_Conn.State <> adStateOpen Then
      g_Conn.CommandTimeout = TimeOutInSeconds
      g_Conn.CursorLocation = adUseClient '//ARS-20120314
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


