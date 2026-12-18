Attribute VB_Name = "modMain"
Option Explicit

Public g_CU As PDSIUOM.uom
Public g_CUsi As PDSIUOM.uomsi
Public g_Conn As ADODB.Connection

Public g_ConnectionString As String
Public g_UnitStr As String

Public g_WellID As String
Public g_HoleID As String
Public g_UserSet As String
Public g_ElevationCode As String
Public g_RWEB_Path As String

Public Enum WizStateConstants
   wzNoState = 0
   wzCancel
   wzFinish
   wzBack
   wzNext
End Enum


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


Public Const GWL_WNDPROC = -4

Declare Sub CopyMemory Lib "Kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)

Declare Function CallWindowProc Lib "USER32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Declare Function SetWindowLong Lib "USER32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Public Type NMHDR
   hwndFrom As Long  'Window handle of control sending message
   idfrom As Long    'Identifier of control sending message
   code As Long      'Specifies the notification code
End Type

Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type

Global Const WM_NOTIFY = &H4E
Global Const WM_DESTROY = &H2
Global Const WM_SIZE = &H5
Global Const WM_SIZING = &H214

Global Const LVN_FIRST = -100&
Global Const LVN_BEGINDRAG = (LVN_FIRST - 9)


'wParam for WM_SIZING message
Global Const WMSZ_LEFT = 1
Global Const WMSZ_RIGHT = 2
Global Const WMSZ_TOP = 3
Global Const WMSZ_TOPLEFT = 4
Global Const WMSZ_TOPRIGHT = 5
Global Const WMSZ_BOTTOM = 6
Global Const WMSZ_BOTTOMLEFT = 7
Global Const WMSZ_BOTTOMRIGHT = 8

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

Public Sub GetWellElevationCode(ByVal szWellID As String)
Dim ors As ADODB.Recordset
Dim sSQL As String

   On Error GoTo exit_sub
   
   g_ElevationCode = "SS"
   sSQL = "SELECT Elevation_Code "
   sSQL = sSQL & " FROM Well_Table, LU_Well_Elevations"
   sSQL = sSQL & " WHERE Well_Table.WEAuto = LU_Well_Elevations.WEAuto"
   sSQL = sSQL & " AND Seq=" & SqlChar(szWellID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If Not IsNull(ors.Fields("Elevation_Code").Value) Then
            g_ElevationCode = ors.Fields("Elevation_Code").Value
         End If
      End If
   End If
   ReleaseObject ors
   
exit_sub:
   ReleaseObject ors
   RWEB_Close
End Sub


Public Sub LogError(ByVal err_no As Long, ByVal err_desc As String, ByVal module_name As String)
Dim sMsg As String
Dim sMsgHdr As String

Dim objFSO As Scripting.FileSystemObject
Dim objTextStream As Scripting.TextStream

   sMsgHdr = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf
   sMsg = "Error: " & err_no & " from " & module_name & ": " & err_desc
   MsgBox sMsgHdr & sMsg, vbOKOnly, "Unexpected Error"
   
   On Error Resume Next
   Set objFSO = New Scripting.FileSystemObject
   Set objTextStream = objFSO.OpenTextFile(g_RWEB_Path & "Error.log", ForAppending, True)
   
   If Not (objTextStream Is Nothing) Then
      sMsg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & sMsg
      objTextStream.WriteLine sMsg
   End If
   
   If Not (objTextStream Is Nothing) Then
      objTextStream.Close
   End If
   
   ReleaseObject objTextStream
   ReleaseObject objFSO
End Sub
