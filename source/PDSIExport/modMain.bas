Attribute VB_Name = "modMain"
Option Explicit

Public g_CU As PDSIUOM.uom
Public g_Conn As ADODB.Connection

Public g_ConnectionString As String
Public g_UnitStr As String

Public g_WellID As String
Public g_HoleID As String
Public g_UserSet As String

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
