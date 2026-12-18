Attribute VB_Name = "ContextIDs"
Option Explicit
Global Const Hlp_AddxEdit_Cement = 10    'Main Help Window
Global Const Hlp_Select_Well = 20    'Main Help Window
Global Const Hlp_AddxEdit_Targets = 30    'Main Help Window
Global Const Hlp_View_Targets = 40    'Main Help Window
Global Const Hlp_View_Interests = 50    'Main Help Window
Global Const Hlp_AddxEdit_Interest = 60    'Main Help Window
Global Const Hlp_View_Casing = 70    'Main Help Window
Global Const Hlp_AddxEdit_Casing = 80    'Main Help Window
Global Const Hlp_View_Formation = 90    'Main Help Window
Global Const Hlp_AddxEdit_Formation = 100    'Main Help Window
Global Const Hlp_View_Cement = 110    'Main Help Window
Global Const Hlp_AddxEdit_Lithology = 120    'Main Help Window
Global Const Hlp_GeoIS_Geological = 130    'Main Help Window
Global Const Hlp_x_ = 1410    'Main Help Window
Global Const Hlp_x_1 = 1420    'Main Help Window
Global Const Hlp_x_2 = 1430    'Main Help Window
Global Const Hlp_x_3 = 1440    'Main Help Window
Global Const Hlp_Well_Diary = 1450    'Main Help Window
Global Const Hlp_x_4 = 1460    'Main Help Window
Global Const Hlp_x_5 = 1470    'Main Help Window
Global Const Hlp_AddxEdit_Cuttings = 1480    'Main Help Window
Global Const Hlp_Edit_Lithology = 1490    'Main Help Window
Global Const Hlp_Daily_Geological = 1500    'Main Help Window
Global Const Hlp_AddxEdit_Interval = 1510    'Main Help Window
Global Const Hlp_Cuttings_Description = 1520    'Main Help Window
Global Const Hlp_View_Intervals = 1530    'Main Help Window
Global Const Hlp_Print_Reports = 1540    'Main Help Window
Global Const Hlp_View_Gas = 1550    'Main Help Window
Global Const Hlp_AddxEdit_Gas = 1560    'Main Help Window
Global Const Hlp_Cuttings_Description1 = 1570    'Main Help Window
Global Const Hlp_frmAddIndicator_ = 1580    'Main Help Window
Global Const Hlp_AddxEdit_Daily = 1590    'Main Help Window
Global Const Hlp_Abbreviations_List = 1600    'Main Help Window
Global Const Hlp_Add_x = 1610    'Main Help Window
Global Const Hlp_Formation_Tops = 1620    'Main Help Window
Global Const Hlp_frmWait_ = 1630    'Main Help Window
Global Const Hlp_Print_Reports1 = 1640    'Main Help Window
Global Const Hlp_View_Gas1 = 1650    'Main Help Window
Global Const Hlp_frmAddIndicator_1 = 1660    'Main Help Window
Global Const HELP_CONTEXT = &H1 '  Display topic in ulTopic
Global Const HELP_QUIT = &H2    '  Terminate help
Global Const HELP_INDEX = &H3   '  Display index
Global Const HELP_HELPONHELP = &H4      '  Display help on using help
Global Const HELP_SETINDEX = &H5        '  Set the current Index for multi index help
Global Const HELP_KEY = &H101           '  Display topic for keyword in offabData
Global Const HELP_MULTIKEY = &H201
Global Const HELP_CONTENTS = &H3     ' Display Help for a particular topic
Global Const HELP_SETCONTENTS = &H5  ' Display Help contents topic
Global Const HELP_CONTEXTPOPUP = &H8 ' Display Help topic in popup window
Global Const HELP_FORCEFILE = &H9    ' Ensure correct Help file is displayed
Global Const HELP_COMMAND = &H102    ' Execute Help macro
Global Const HELP_PARTIALKEY = &H105 ' Display topic found in keyword list
Global Const HELP_SETWINPOS = &H203  ' Display and position Help window

#If Win32 Then
    Type HELPWININFO
      wStructSize As Long
      X As Long
      Y As Long
      dX As Long
      dY As Long
      wMax As Long
      rgChMember As String * 2
    End Type
    Declare Function WinHelp Lib "User32" Alias "WinHelpA" (ByVal hWnd As Long, ByVal lpHelpFile As String, ByVal wCommand As Long, ByVal dwData As Any) As Long
    Declare Function WinHelpByInfo Lib "User32" Alias "WinHelpA" (ByVal hWnd As Long, ByVal lpHelpFile As String, ByVal wCommand As Long, dwData As HELPWININFO) As Long
    Declare Function WinHelpByStr Lib "User32" Alias "WinHelpA" (ByVal hWnd As Long, ByVal lpHelpFile As String, ByVal wCommand As Long, ByVal dwData$) As Long
    Declare Function WinHelpByNum Lib "User32" Alias "WinHelpA" (ByVal hWnd As Long, ByVal lpHelpFile As String, ByVal wCommand As Long, ByVal dwData&) As Long
    Dim m_hWndMainWindow As Long ' hWnd to tell WINHELP the helpfile owner

#Else
    Type HELPWININFO
        wStructSize As Integer
        X As Integer
        Y As Integer
        dX As Integer
        dY As Integer
        wMax As Integer
        rgChMember As String * 2
    End Type
    Declare Function WinHelp Lib "User" (ByVal hWnd As Integer, ByVal lpHelpFile As String, ByVal wCommand As Integer, ByVal dwData As Any) As Integer
    Declare Function WinHelpByInfo Lib "User" Alias "WinHelp" (ByVal hWnd As Integer, ByVal lpHelpFile As String, ByVal wCommand As Integer, dwData As HELPWININFO) As Integer
    Declare Function WinHelpByStr Lib "User" Alias "WinHelp" (ByVal hWnd As Integer, ByVal lpHelpFile As String, ByVal wCommand As Integer, ByVal dwData$) As Integer
    Declare Function WinHelpByNum Lib "User" Alias "WinHelp" (ByVal hWnd As Integer, ByVal lpHelpFile As String, ByVal wCommand As Integer, ByVal dwData&) As Integer
    Dim m_hWndMainWindow As Integer ' hWnd to tell WINHELP the helpfile owner

#End If
Dim MainWindowInfo As HELPWININFO
Sub SetAppHelp(ByVal hWndMainWindow)
On Error Resume Next
    m_hWndMainWindow = hWndMainWindow
    If Right$(Trim$(App.Path), 1) = "\" Then
        App.HelpFile = App.Path + "GEOIS.HLP"
    Else
        App.HelpFile = App.Path + "\GEOIS.HLP"
    End If
#If Win32 Then
    MainWindowInfo.wStructSize = 26
#Else
    MainWindowInfo.wStructSize = 14
#End If
    MainWindowInfo.X = 256
    MainWindowInfo.Y = 256
    MainWindowInfo.dX = 512
    MainWindowInfo.dY = 512
    MainWindowInfo.rgChMember = Chr$(0) + Chr$(0)
End Sub
Sub QuitHelp()
On Error Resume Next
    Dim Result As Variant
    Result = WinHelp(m_hWndMainWindow, App.HelpFile, HELP_QUIT, Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0))
End Sub
Sub ShowHelpTopic(ByVal ContextID As Long)
    Dim Result As Variant

    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile, HELP_CONTEXT, CLng(ContextID))

End Sub
Sub ShowHelpTopic2(ByVal ContextID As Long)
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile & ">HlpWnd02", HELP_CONTEXT, CLng(ContextID))

End Sub
Sub ShowHelpTopic3(ByVal ContextID As Long)
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile & ">HlpWnd03", HELP_CONTEXT, CLng(ContextID))

End Sub
Sub ShowGlossary()
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile, HELP_CONTEXT, CLng(64000))

End Sub
Sub ShowPopupHelp(ByVal ContextID As Long)
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile, HELP_CONTEXTPOPUP, CLng(ContextID))

End Sub
Sub DoHelpMacro(ByVal MacroString As String)

On Error Resume Next
'=====================================================================
'  FOR POPUP HELP IN RESPONSE TO A COMMAND BUTTON ...
'=====================================================================
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByStr(m_hWndMainWindow, App.HelpFile, HELP_COMMAND, ByVal (MacroString))

End Sub
Sub ShowHelpContents()
'=====================================================================
'  DISPLAY HELP STARTUP TOPIC IN RESPONSE TO A COMMAND BUTTON or MENU ...
'=====================================================================
On Error Resume Next
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile, HELP_CONTENTS, CLng(0))

End Sub
Sub ShowHelpOnHelp()
'=====================================================================
'  DISPLAY HELP for WINHELP.EXE  ...
'=====================================================================
'
    Dim Result As Variant
On Error Resume Next
    Result = WinHelpByNum(m_hWndMainWindow, App.HelpFile, HELP_HELPONHELP, CLng(0))

End Sub

Sub SearchHelp()
On Error Resume Next
'=====================================================================
'  TO ADD KEYWORD SEARCH CAPABILITY...
'=====================================================================
'     o   In your Help|Search menu selection, simply enter:
'         Call SearchHelp() 'To invoke helpfile keyword search dialog
'
    Dim Result As Variant

    Result = WinHelp(m_hWndMainWindow, App.HelpFile, HELP_PARTIALKEY, ByVal "")

End Sub

Sub SearchHelpKeyWord(Argument As String)

'=====================================================================
'  TO ADD KEYWORD SEARCH CAPABILITY...
'=====================================================================
'     o   In your Help|Search menu selection, simply enter:
'         Call SearchHelp() 'To invoke helpfile keyword search dialog
'
 On Error Resume Next
    Dim Result As Variant

    Result = WinHelp(m_hWndMainWindow, App.HelpFile, HELP_PARTIALKEY, ByVal Trim$(Argument))

End Sub
Sub HelpWindowSize(X As Integer, Y As Integer, wx As Integer, wy As Integer)
On Error Resume Next
'=====================================================================
'  TO SET THE SIZE AND POSITION OF THE MAIN HELP WINDOW...
'=====================================================================
    Dim Result As Variant
    MainWindowInfo.X = X
    MainWindowInfo.Y = Y
    MainWindowInfo.dX = wx
    MainWindowInfo.dY = wy
    Result = WinHelpByInfo(m_hWndMainWindow, App.HelpFile, HELP_SETWINPOS, MainWindowInfo)
End Sub
