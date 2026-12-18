Attribute VB_Name = "System"
Option Explicit
Option Base 0

Public Const GW_HWNDPREV = 3
Global Const WAIT_TIMEOUT = &H102&
Global Const SYNCHRONIZE = &H100000

Public Declare Function GetTickCount Lib "kernel32" () As Long

Declare Function OpenIcon Lib "USER32" (ByVal hwnd As Long) As Long
Declare Function FindWindow Lib "USER32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Declare Function GetWindow Lib "USER32" (ByVal hwnd As Long, ByVal wCmd As Long) As Long
Declare Function SetForegroundWindow Lib "USER32" (ByVal hwnd As Long) As Long
Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Declare Function KillTimer Lib "USER32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long

Private Declare Function SHGetFolderPath Lib "shfolder" _
    Alias "SHGetFolderPathA" _
    (ByVal hwndOwner As Long, ByVal nFolder As Long, _
    ByVal hToken As Long, ByVal dwFlags As Long, _
    ByVal pszPath As String) As Long

Private Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long
Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Private Declare Function SHGetFolderLocation Lib "shell32" (hwnd As Long, nFolder As Long, hToken As Long, dwReserved As Long, ppidl As Long) As Long

Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function IsWow64Process Lib "kernel32" (ByVal hProc As Long, bWow64Process As Boolean) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long

Private Const S_OK = &H0                ' Success
Private Const S_FALSE = &H1             ' The Folder is valid, but does not exist
Private Const E_INVALIDARG = &H80070057 ' Invalid CSIDL Value

Private Const CSIDL_LOCAL_APPDATA = &H1C&
Private Const CSIDL_FLAG_CREATE = &H8000&

Private Const SHGFP_TYPE_CURRENT = 0
Private Const SHGFP_TYPE_DEFAULT = 1
Private Const MAX_PATH = 260

Enum Folders
 Desktop = &H0
 Internet = &H1
 Programs = &H2
 ControlsFolder = &H3
 Printers = &H4
 Personal = &H5
 Favorites = &H6
 Startup = &H7
 Recent = &H8
 SendTo = &H9
 RecycleBin = &HA
 StartMenu = &HB
 DesktopDirectory = &H10
 Drives = &H11
 Network = &H12
 Nethood = &H13
 Fonts = &H14
 Templates = &H15
 Common_StartMenu = &H16
 Common_Programs = &H17
 Common_StartUp = &H18
 Common_DesktopDirectory = &H19
 ApplicationData = &H1A
 PrintHood = &H1B
 AltStartUp = &H1D
 Common_AltStartUp = &H1E
 Common_Favorites = &H1F
 InternetCache = &H20
 Cookies = &H21
 History = &H22
End Enum

'Enum for the Flags of the BrowseForFolder API function
Enum BrowseForFolderFlags
    ReturnOnlyFileSystemFolders = &H1
    DontGoBelowDomain = &H2
    IncludeStatusText = &H4
    ReturnFileSystemAncestors = &H8
    IncludeTextBox = &H10
    Validate = &H20
    NewDialogStyle = &H40
    BrowseIncludeURLs = &H80
    UAHint = &H100
    NoNewFolderButton = &H200
    BrowseForComputer = &H1000
    BrowseForPrinter = &H2000
    BrowseIncludeFiles = &H4000
    Shareable = &H8000
End Enum

 
'BrowseInfo is a type used with the SHBrowseForFolder API call
Private Type BrowseInfo
     hwndOwner As Long
     pidlroot As Long
     pszDisplayName As Long
     lpszTitle As Long
     ulFlags As Long
     lpfnCallback As Long
     lParam As Long
     iImage As Long
End Type


Private Type PALETTEENTRY
   peRed As Byte
   peGreen As Byte
   peBlue As Byte
   peFlags As Byte
End Type

Private Type LOGPALETTE
   palVersion As Integer
   palNumEntries As Integer
   palPalEntry(255) As PALETTEENTRY  ' Enough for 256 colors.
End Type

Private Type GUID
   Data1 As Long
   Data2 As Integer
   Data3 As Integer
   Data4(7) As Byte
End Type

'#If Win32 Then

   Private Const RASTERCAPS As Long = 38
   Private Const RC_PALETTE As Long = &H100
   Private Const SIZEPALETTE As Long = 104

   Private Const BITSPIXEL = 12
   Private Const NUMCOLORS = 24

   Private Type RECT
      Left As Long
      Top As Long
      Right As Long
      Bottom As Long
   End Type

   Private Declare Function CreateCompatibleDC Lib "GDI32" ( _
      ByVal hDC As Long) As Long
   Private Declare Function CreateCompatibleBitmap Lib "GDI32" ( _
      ByVal hDC As Long, ByVal nWidth As Long, _
      ByVal nHeight As Long) As Long
   Private Declare Function GetDeviceCaps Lib "GDI32" ( _
      ByVal hDC As Long, ByVal iCapabilitiy As Long) As Long
   Private Declare Function GetSystemPaletteEntries Lib "GDI32" ( _
      ByVal hDC As Long, ByVal wStartIndex As Long, _
      ByVal wNumEntries As Long, lpPaletteEntries As PALETTEENTRY) _
      As Long
   Private Declare Function CreatePalette Lib "GDI32" ( _
      lpLogPalette As LOGPALETTE) As Long
   Private Declare Function SelectObject Lib "GDI32" ( _
      ByVal hDC As Long, ByVal hObject As Long) As Long
   Private Declare Function BitBlt Lib "GDI32" ( _
      ByVal hDCDest As Long, ByVal XDest As Long, _
      ByVal YDest As Long, ByVal nWidth As Long, _
      ByVal nHeight As Long, ByVal hDCSrc As Long, _
      ByVal XSrc As Long, ByVal YSrc As Long, ByVal dwRop As Long) _
      As Long
   Private Declare Function DeleteDC Lib "GDI32" ( _
      ByVal hDC As Long) As Long
   Private Declare Function GetForegroundWindow Lib "USER32" () _
      As Long
   Private Declare Function SelectPalette Lib "GDI32" ( _
      ByVal hDC As Long, ByVal hPalette As Long, _
      ByVal bForceBackground As Long) As Long
   Private Declare Function RealizePalette Lib "GDI32" ( _
      ByVal hDC As Long) As Long
   Private Declare Function GetWindowDC Lib "USER32" ( _
      ByVal hwnd As Long) As Long
   Private Declare Function GetDC Lib "USER32" ( _
      ByVal hwnd As Long) As Long
   Private Declare Function GetWindowRect Lib "USER32" ( _
      ByVal hwnd As Long, lpRect As RECT) As Long
   Private Declare Function ReleaseDC Lib "USER32" ( _
      ByVal hwnd As Long, ByVal hDC As Long) As Long
   Private Declare Function GetDesktopWindow Lib "USER32" () As Long

   Private Type PicBmp
      Size As Long
      Type As Long
      hBmp As Long
      hPal As Long
      Reserved As Long
   End Type

   Private Declare Function OleCreatePictureIndirect _
      Lib "olepro32.dll" (PicDesc As PicBmp, RefIID As GUID, _
      ByVal fPictureOwnsHandle As Long, IPic As IPicture) As Long

'#ElseIf Win16 Then
'
'   Private Const RASTERCAPS As Integer = 38
'   Private Const RC_PALETTE As Integer = &H100
'   Private Const SIZEPALETTE As Integer = 104
'
'   Private Type RECT
'      Left As Integer
'      Top As Integer
'      Right As Integer
'      Bottom As Integer
'   End Type
'
'   Private Declare Function CreateCompatibleDC Lib "GDI" ( _
'      ByVal hDC As Integer) As Integer
'   Private Declare Function CreateCompatibleBitmap Lib "GDI" ( _
'      ByVal hDC As Integer, ByVal nWidth As Integer, _
'      ByVal nHeight As Integer) As Integer
'   Private Declare Function GetDeviceCaps Lib "GDI" ( _
'      ByVal hDC As Integer, ByVal iCapabilitiy As Integer) As Integer
'   Private Declare Function GetSystemPaletteEntries Lib "GDI" ( _
'      ByVal hDC As Integer, ByVal wStartIndex As Integer, _
'      ByVal wNumEntries As Integer, _
'      lpPaletteEntries As PALETTEENTRY) As Integer
'   Private Declare Function CreatePalette Lib "GDI" ( _
'      lpLogPalette As LOGPALETTE) As Integer
'   Private Declare Function SelectObject Lib "GDI" ( _
'      ByVal hDC As Integer, ByVal hObject As Integer) As Integer
'   Private Declare Function BitBlt Lib "GDI" ( _
'      ByVal hDCDest As Integer, ByVal XDest As Integer, _
'      ByVal YDest As Integer, ByVal nWidth As Integer, _
'      ByVal nHeight As Integer, ByVal hDCSrc As Integer, _
'      ByVal XSrc As Integer, ByVal YSrc As Integer, _
'      ByVal dwRop As Long) As Integer
'   Private Declare Function DeleteDC Lib "GDI" ( _
'      ByVal hDC As Integer) As Integer
'   Private Declare Function GetForegroundWindow Lib "USER" _
'      Alias "GetActiveWindow" () As Integer
'   Private Declare Function SelectPalette Lib "USER" ( _
'      ByVal hDC As Integer, ByVal hPalette As Integer, ByVal _
'      bForceBackground As Integer) As Integer
'   Private Declare Function RealizePalette Lib "USER" ( _
'      ByVal hDC As Integer) As Integer
'   Private Declare Function GetWindowDC Lib "USER" ( _
'      ByVal hwnd As Integer) As Integer
'   Private Declare Function GetDC Lib "USER" ( _
'      ByVal hwnd As Integer) As Integer
'   Private Declare Function GetWindowRect Lib "USER" ( _
'      ByVal hwnd As Integer, lpRect As RECT) As Integer
'   Private Declare Function ReleaseDC Lib "USER" ( _
'      ByVal hwnd As Integer, ByVal hDC As Integer) As Integer
'   Private Declare Function GetDesktopWindow Lib "USER" () As Integer
'
'   Private Type PicBmp
'      Size As Integer
'      Type As Integer
'      hBmp As Integer
'      hPal As Integer
'      Reserved As Integer
'   End Type
'
'   Private Declare Function OleCreatePictureIndirect _
'      Lib "oc25.dll" (PictDesc As PicBmp, RefIID As GUID, _
'      ByVal fPictureOwnsHandle As Integer, IPic As IPicture) _
'      As Integer
'
'#End If

Private Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String, ByVal cchData As Long) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Const LOCALE_SCURRENCY As Long = &H14
Private Const LOCALE_SDECIMAL As Long = &HE
'


Public Function WindowIsOpen(pstrWindow As String) As Boolean
    WindowIsOpen = (FindWindow(vbNullString, pstrWindow) <> 0)
End Function

Sub ActivatePrevInstance(ByVal sWindowName As String)
Dim OldTitle As String
Dim PrevHndl As Long
Dim result As Long

    'Save the title of the application.
    OldTitle = sWindowName 'App.Title
    
    'Rename the title of this application so FindWindow
    'will not find this application instance.
    App.Title = "unwanted instance"

    'PrevHndl = FindWindow("ThunderRTMain", OldTitle)       'VB4 class name
    'PrevHndl = FindWindow("ThunderRT5Main", OldTitle)      'VB5 class name
    PrevHndl = FindWindow("ThunderRT6Main", OldTitle)       'VB6 class name

    'Check if found
    If PrevHndl = 0 Then
        Exit Sub    'No previous instance found.
    End If

    PrevHndl = GetWindow(PrevHndl, GW_HWNDPREV) 'Get handle to previous window.
    result = OpenIcon(PrevHndl)                 'Restore minimzed program.
    result = SetForegroundWindow(PrevHndl)      'Activate the application.

#If Not ACTIVEX Then
    End     'End the application.
#End If

End Sub
 

Sub WaitForTermination(pid As Long)
'used to be (pid as long, cmdButton as object)
   
Dim phnd As Long, res As Long
   
   ' Disable the button to prevent reentrancy
   ' cmdButton.Enabled = False
 
    phnd = OpenProcess(SYNCHRONIZE, 0, pid)
    
    Do While True
        res = WaitForSingleObject(phnd, 0)
        If res <> WAIT_TIMEOUT Then
          Exit Do
        End If
        
        DoEvents
    Loop
    
   'cmdButton.Enabled = True
    Call CloseHandle(phnd)
    
End Sub



      '--------------------------------------------------------------------
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' Visual Basic 4.0 16/32 Capture Routines
      '
      ' This module contains several routines for capturing windows into a
      ' picture.  All the routines work on both 16 and 32 bit Windows
      ' platforms.
      ' The routines also have palette support.
      '
      ' CreateBitmapPicture - Creates a picture object from a bitmap and
      ' palette.
      ' CaptureWindow - Captures any window given a window handle.
      ' CaptureActiveWindow - Captures the active window on the desktop.
      ' CaptureForm - Captures the entire form.
      ' CaptureClient - Captures the client area of a form.
      ' CaptureScreen - Captures the entire screen.
      ' PrintPictureToFitPage - prints any picture as big as possible on
      ' the page.
      '
      ' NOTES
      '    - No error trapping is included in these routines.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CreateBitmapPicture
      '    - Creates a bitmap type Picture object from a bitmap and
      '      palette.
      '
      ' hBmp
      '    - Handle to a bitmap.
      '
      ' hPal
      '    - Handle to a Palette.
      '    - Can be null if the bitmap doesn't use a palette.
      '
      ' Returns
      '    - Returns a Picture object containing the bitmap.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
'      #If Win32 Then
         Public Function CreateBitmapPicture(ByVal hBmp As Long, _
            ByVal hPal As Long) As Picture

            Dim r As Long
'      #ElseIf Win16 Then
'         Public Function CreateBitmapPicture(ByVal hBmp As Integer, _
'            ByVal hPal As Integer) As Picture
'
'            Dim r As Integer
'      #End If
         Dim Pic As PicBmp
         ' IPicture requires a reference to "Standard OLE Types."
         Dim IPic As IPicture
         Dim IID_IDispatch As GUID

         ' Fill in with IDispatch Interface ID.
         With IID_IDispatch
            .Data1 = &H20400
            .Data4(0) = &HC0
            .Data4(7) = &H46
         End With

         ' Fill Pic with necessary parts.
         With Pic
            .Size = Len(Pic)          ' Length of structure.
            .Type = vbPicTypeBitmap   ' Type of Picture (bitmap).
            .hBmp = hBmp              ' Handle to bitmap.
            .hPal = hPal              ' Handle to palette (may be null).
         End With

         ' Create Picture object.
         r = OleCreatePictureIndirect(Pic, IID_IDispatch, 1, IPic)

         ' Return the new Picture object.
         Set CreateBitmapPicture = IPic
      End Function

Public Sub GetDevCaps(ByVal hWndSrc As Long)
Dim r As Long
Dim hDCSrc As Long
Dim nBitsPerPixel As Long
Dim nColors As Long
         
   hDCSrc = GetWindowDC(hWndSrc) ' Get device context for entire
   
   nBitsPerPixel = GetDeviceCaps(hDCSrc, BITSPIXEL)
   nColors = GetDeviceCaps(hDCSrc, NUMCOLORS)

   r = ReleaseDC(hWndSrc, hDCSrc)

End Sub

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CaptureWindow
      '    - Captures any portion of a window.
      '
      ' hWndSrc
      '    - Handle to the window to be captured.
      '
      ' Client
      '    - If True CaptureWindow captures from the client area of the
      '      window.
      '    - If False CaptureWindow captures from the entire window.
      '
      ' LeftSrc, TopSrc, WidthSrc, HeightSrc
      '    - Specify the portion of the window to capture.
      '    - Dimensions need to be specified in pixels.
      '
      ' Returns
      '    - Returns a Picture object containing a bitmap of the specified
      '      portion of the window that was captured.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      ''''''
      '
'      #If Win32 Then
         Public Function CaptureWindow(ByVal hWndSrc As Long, _
            ByVal Client As Boolean, ByVal LeftSrc As Long, _
            ByVal TopSrc As Long, ByVal WidthSrc As Long, _
            ByVal HeightSrc As Long) As Picture

            Dim hDCMemory As Long
            Dim hBmp As Long
            Dim hBmpPrev As Long
            Dim r As Long
            Dim hDCSrc As Long
            Dim hPal As Long
            Dim hPalPrev As Long
            Dim RasterCapsScrn As Long
            Dim HasPaletteScrn As Long
            Dim PaletteSizeScrn As Long
'      #ElseIf Win16 Then
'         Public Function CaptureWindow(ByVal hWndSrc As Integer, _
'            ByVal Client As Boolean, ByVal LeftSrc As Integer, _
'            ByVal TopSrc As Integer, ByVal WidthSrc As Long, _
'            ByVal HeightSrc As Long) As Picture
'
'            Dim hDCMemory As Integer
'            Dim hBmp As Integer
'            Dim hBmpPrev As Integer
'            Dim r As Integer
'            Dim hDCSrc As Integer
'            Dim hPal As Integer
'            Dim hPalPrev As Integer
'            Dim RasterCapsScrn As Integer
'            Dim HasPaletteScrn As Integer
'            Dim PaletteSizeScrn As Integer
'      #End If
         Dim LogPal As LOGPALETTE

         ' Depending on the value of Client get the proper device context.
         If Client Then
            hDCSrc = GetDC(hWndSrc) ' Get device context for client area.
         Else
            hDCSrc = GetWindowDC(hWndSrc) ' Get device context for entire
                                          ' window.
         End If

         ' Create a memory device context for the copy process.
         hDCMemory = CreateCompatibleDC(hDCSrc)
         ' Create a bitmap and place it in the memory DC.
         hBmp = CreateCompatibleBitmap(hDCSrc, WidthSrc, HeightSrc)
         hBmpPrev = SelectObject(hDCMemory, hBmp)

         ' Get screen properties.
         RasterCapsScrn = GetDeviceCaps(hDCSrc, RASTERCAPS) ' Raster
                                                            ' capabilities.
         HasPaletteScrn = RasterCapsScrn And RC_PALETTE       ' Palette
                                                              ' support.
         PaletteSizeScrn = GetDeviceCaps(hDCSrc, SIZEPALETTE) ' Size of
                                                              ' palette.

         ' If the screen has a palette make a copy and realize it.
         If HasPaletteScrn And (PaletteSizeScrn = 256) Then
            ' Create a copy of the system palette.
            LogPal.palVersion = &H300
            LogPal.palNumEntries = 256
            r = GetSystemPaletteEntries(hDCSrc, 0, 256, _
                LogPal.palPalEntry(0))
            hPal = CreatePalette(LogPal)
            ' Select the new palette into the memory DC and realize it.
            hPalPrev = SelectPalette(hDCMemory, hPal, 0)
            r = RealizePalette(hDCMemory)
         End If

         ' Copy the on-screen image into the memory DC.
         r = BitBlt(hDCMemory, 0, 0, WidthSrc, HeightSrc, hDCSrc, _
            LeftSrc, TopSrc, vbSrcCopy)

      ' Remove the new copy of the  on-screen image.
         hBmp = SelectObject(hDCMemory, hBmpPrev)

         ' If the screen has a palette get back the palette that was
         ' selected in previously.
         If HasPaletteScrn And (PaletteSizeScrn = 256) Then
            hPal = SelectPalette(hDCMemory, hPalPrev, 0)
         End If

         ' Release the device context resources back to the system.
         r = DeleteDC(hDCMemory)
         r = ReleaseDC(hWndSrc, hDCSrc)

         ' Call CreateBitmapPicture to create a picture object from the
         ' bitmap and palette handles. Then return the resulting picture
         ' object.
         Set CaptureWindow = CreateBitmapPicture(hBmp, hPal)
      End Function

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CaptureScreen
      '    - Captures the entire screen.
      '
      ' Returns
      '    - Returns a Picture object containing a bitmap of the screen.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      Public Function CaptureScreen() As Picture
'         #If Win32 Then
            Dim hWndScreen As Long
'         #ElseIf Win16 Then
'            Dim hWndScreen As Integer
'         #End If

         ' Get a handle to the desktop window.
         hWndScreen = GetDesktopWindow()

         ' Call CaptureWindow to capture the entire desktop give the handle
         ' and return the resulting Picture object.

         Set CaptureScreen = CaptureWindow(hWndScreen, False, 0, 0, _
            Screen.Width \ Screen.TwipsPerPixelX, _
            Screen.Height \ Screen.TwipsPerPixelY)
      End Function

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CaptureForm
      '    - Captures an entire form including title bar and border.
      '
      ' frmSrc
      '    - The Form object to capture.
      '
      ' Returns
      '    - Returns a Picture object containing a bitmap of the entire
      '      form.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      Public Function CaptureForm(frmSrc As Form) As Picture
         ' Call CaptureWindow to capture the entire form given its window
         ' handle and then return the resulting Picture object.
         Set CaptureForm = CaptureWindow(frmSrc.hwnd, False, 0, 0, _
            frmSrc.ScaleX(frmSrc.Width, vbTwips, vbPixels), _
            frmSrc.ScaleY(frmSrc.Height, vbTwips, vbPixels))
      End Function

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CaptureClient
      '    - Captures the client area of a form.
      '
      ' frmSrc
      '    - The Form object to capture.
      '
      ' Returns
      '    - Returns a Picture object containing a bitmap of the form's
      '      client area.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      Public Function CaptureClient(frmSrc As Form) As Picture
         ' Call CaptureWindow to capture the client area of the form given
         ' its window handle and return the resulting Picture object.
         Set CaptureClient = CaptureWindow(frmSrc.hwnd, True, 0, 0, _
            frmSrc.ScaleX(frmSrc.ScaleWidth, frmSrc.ScaleMode, vbPixels), _
            frmSrc.ScaleY(frmSrc.ScaleHeight, frmSrc.ScaleMode, vbPixels))
      End Function


'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'
' CaptureWindowByHandle
'    - Captures the window on the screen given the window handle.
'
' hWndSrc
'    - The handle of the window object to capture.
'
' Returns
'    - Returns a Picture object containing a bitmap of the window
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'
Public Function CaptureWindowByHandle(ByVal hWndSrc As Long) As Picture
Dim r As Long
Dim RectActive As RECT

   ' Get the dimensions of the window.
   r = GetWindowRect(hWndSrc, RectActive)

   ' Call CaptureWindow to capture the window given its
   ' handle and return the Resulting Picture object.
   Set CaptureWindowByHandle = CaptureWindow(hWndSrc, False, 0, 0, _
         RectActive.Right - RectActive.Left, _
         RectActive.Bottom - RectActive.Top)
End Function


      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' CaptureActiveWindow
      '    - Captures the currently active window on the screen.
      '
      ' Returns
      '    - Returns a Picture object containing a bitmap of the active
      '      window.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      Public Function CaptureActiveWindow() As Picture
'         #If Win32 Then
            Dim hWndActive As Long
            Dim r As Long
'         #ElseIf Win16 Then
'            Dim hWndActive As Integer
'            Dim r As Integer
'         #End If
         Dim RectActive As RECT

         ' Get a handle to the active/foreground window.
         hWndActive = GetForegroundWindow()

         ' Get the dimensions of the window.
         r = GetWindowRect(hWndActive, RectActive)

         ' Call CaptureWindow to capture the active window given its
         ' handle and return the Resulting Picture object.
      Set CaptureActiveWindow = CaptureWindow(hWndActive, False, 0, 0, _
            RectActive.Right - RectActive.Left, _
            RectActive.Bottom - RectActive.Top)
      End Function

      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      ' PrintPictureToFitPage
      '    - Prints a Picture object as big as possible.
      '
      ' Prn
      '    - Destination Printer object.
      '
      ' Pic
      '    - Source Picture object.
      '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      '
      Public Sub PrintPictureToFitPage(Prn As Printer, Pic As Picture)
         Const vbHiMetric As Integer = 8
         Dim PicRatio As Double
         Dim PrnWidth As Double
         Dim PrnHeight As Double
         Dim PrnRatio As Double
         Dim PrnPicWidth As Double
         Dim PrnPicHeight As Double

         ' Determine if picture should be printed in landscape or portrait
         ' and set the orientation.
         If Pic.Height >= Pic.Width Then
            Prn.Orientation = vbPRORPortrait   ' Taller than wide.
         Else
            Prn.Orientation = vbPRORLandscape  ' Wider than tall.
         End If

         ' Calculate device independent Width-to-Height ratio for picture.
         PicRatio = Pic.Width / Pic.Height

         ' Calculate the dimentions of the printable area in HiMetric.
         PrnWidth = Prn.ScaleX(Prn.ScaleWidth, Prn.ScaleMode, vbHiMetric)
         PrnHeight = Prn.ScaleY(Prn.ScaleHeight, Prn.ScaleMode, vbHiMetric)
         ' Calculate device independent Width to Height ratio for printer.
         PrnRatio = PrnWidth / PrnHeight

         ' Scale the output to the printable area.
         If PicRatio >= PrnRatio Then
            ' Scale picture to fit full width of printable area.
            PrnPicWidth = Prn.ScaleX(PrnWidth, vbHiMetric, Prn.ScaleMode)
            PrnPicHeight = Prn.ScaleY(PrnWidth / PicRatio, vbHiMetric, _
               Prn.ScaleMode)
         Else
            ' Scale picture to fit full height of printable area.
            PrnPicHeight = Prn.ScaleY(PrnHeight, vbHiMetric, Prn.ScaleMode)
            PrnPicWidth = Prn.ScaleX(PrnHeight * PicRatio, vbHiMetric, _
               Prn.ScaleMode)
         End If

         ' Print the picture using the PaintPicture method.
         Prn.PaintPicture Pic, 0, 0, PrnPicWidth, PrnPicHeight
      End Sub
      '--------------------------------------------------------------------



Public Function BrowseForFolder(hwndOwner As Long, Optional Title As String = "", Optional Flags As BrowseForFolderFlags, Optional StartUpSpecialFolder As Folders) As String

    'Variables for use:
     Dim iNull As Integer
     Dim IDList As Long
     Dim result As Long
     Dim Path As String
     Dim bi As BrowseInfo
     Dim ret As String
     If Flags = 0 Then Flags = ReturnOnlyFileSystemFolders 'BIF_RETURNONLYFSDIRS
     
    'Type Settings
     With bi
        ret = CheckFolderID(StartUpSpecialFolder) 'Check if the special folder exists
        If ret <> "" Then .pidlroot = StartUpSpecialFolder 'If there is any valid ID use it
        .hwndOwner = hwndOwner 'Set Owner Window
        .ulFlags = Flags 'Set flags (if any)
        .lpszTitle = lstrcat(Title, Chr(0)) 'Append title string to a long value
        '.lpszTitle = String(300, 0)
        '.lpszTitle = Title + Chr$(0)
     End With

    'Execute the BrowseForFolder shell API and display the dialog
     IDList = SHBrowseForFolder(bi) 'Return ID List (selected path in a long value)
     
    'Get the info out of the dialog
     If IDList Then
        Path = String$(300, 0)
        result = SHGetPathFromIDList(IDList, Path) 'Convert ID list to a string
        iNull = InStr(Path, vbNullChar) 'Get the position of the null character
        If iNull Then Path = Left$(Path, iNull - 1) 'Remove the null character
     End If

    'If Cancel button was clicked, error occured or Non File System Folder was selected then Path = ""
     BrowseForFolder = Path
End Function


'Check special folder locations through API, returns their path if they exist
Function CheckFolderID(Folder As Folders) As String
Dim sPath As String
Dim Retval As Long

' Fill our string buffer
sPath = String(MAX_PATH, 0)

Retval = SHGetFolderPath(0, Folder Or CSIDL_FLAG_CREATE, 0, SHGFP_TYPE_CURRENT, sPath)

Select Case Retval
    Case S_OK
        ' We retrieved the folder successfully
        
        ' All C strings are null terminated
        ' So we need to return the string upto the first null character
        sPath = Left(sPath, InStr(1, sPath, Chr(0)) - 1)
        CheckFolderID = sPath
    Case S_FALSE
        ' The CSIDL in nFolder is valid, but the folder does not exist.
        ' Use CSIDL_FLAG_CREATE to have it created automatically
        CheckFolderID = ""
    Case E_INVALIDARG
        ' nFolder is invalid
        CheckFolderID = ""
End Select
End Function

'Abstract   : Check whether operating system is 64 bit
Public Function IsWindows64Bit() As Boolean

  Dim handle As Long, bolFunc As Boolean
  
  ' Assume initially that this is not a Wow64 process
  bolFunc = False
  
  ' Now check to see if IsWow64Process function exists
  handle = GetProcAddress(GetModuleHandle("kernel32"), "IsWow64Process")
  
  If handle > 0 Then ' IsWow64Process function exists
  ' Now use the function to determine if
  ' we are running under Wow64
    IsWow64Process GetCurrentProcess(), bolFunc
  End If
  
  IsWindows64Bit = bolFunc
  
End Function

'AS-20150129
'Abstract: Wait until requested window is appear on screen or exceeds given timeout (in seconds)
Public Function WaitUntilWindowIsOpen(windowName As String, timeout As Integer) As String

   Dim blnWindowOpen As Boolean
   Dim blnTimeOut As Boolean
   Dim startTime As Date
   Dim message As String
   
   startTime = Now
   blnWindowOpen = False
   blnTimeOut = False
   message = ""
      
   Do While Not blnWindowOpen And Not blnTimeOut
      
      'check is window open yet?
      blnWindowOpen = WindowIsOpen(windowName)
      
      'check timeout
      If Now > DateAdd("s", timeout, startTime) Then
         blnTimeOut = True
      End If
      
      DoEvents
   Loop
   
   If blnTimeOut Then
      message = "Time is out for waiting " & windowName & " to open"
   End If
   
   WaitUntilWindowIsOpen = message
   
End Function

Public Function GetDecimalSeparator() As String
   GetDecimalSeparator = GetCurrentUserLocaleInfo(LOCALE_SDECIMAL)
End Function

Public Function GetCurrencySymbol() As String
   GetCurrencySymbol = GetCurrentUserLocaleInfo(LOCALE_SCURRENCY)
End Function

Public Function GetCurrentUserLocaleInfo(ByVal LocaleCode As Long) As String
   Dim strBuffer As String
   Dim lngLength, lngLCID As Long
   
   lngLCID = GetUserDefaultLCID()
   strBuffer = String(10, vbNullChar)
   lngLength = GetLocaleInfo(lngLCID, LocaleCode, strBuffer, Len(strBuffer))
   
   If lngLength > 0 Then
      GetCurrentUserLocaleInfo = Left$(strBuffer, lngLength - 1)
   Else
      GetCurrentUserLocaleInfo = "."
   End If
End Function
