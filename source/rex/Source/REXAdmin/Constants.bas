Attribute VB_Name = "Constants"
Option Explicit

Public Const ICON_KEY_FOLDER As String = "ClosedFolder"
Public Const ICON_KEY_TEMPLATE As String = "Template"
Public Const ICON_KEY_LINK As String = "Link"
Public Const ICON_KEY_TABLE As String = "Table"
Public Const ICON_KEY_DATABASE As String = "Database"

Public Const ITEM_KEY_DATABASE As String = "Root"
Public Const ITEM_KEY_FOLDER As String = "Folder"
Public Const ITEM_KEY_TEMPLATE As String = "Template"
Public Const ITEM_KEY_LINK As String = "Link"
Public Const ITEM_KEY_TABLE As String = "Table"

Public Const MESSAGE_BOX_CAPTION As String = "REX Admin"
Public Const RECORD_TYPE As String = "QueryTemplate"
Public Const STRING_DEFAULT As String = "<Default>"

Public Const FOLDER_NAME_NEW_EXPORT As String = "New Templates"
Public Const FOLDER_NAME_SHARED_FOLDER As String = "Shared Templates"
Public Const FOLDER_NAME_MY_EXPORT As String = "My Templates"
Public Const FOLDER_NAME_NAMED_TEMPLATES As String = "Named Templates"

'SetWindowPos Flags
Public Const SWP_NOSIZE As Long = &H1&
Public Const SWP_NOMOVE As Long = &H2&
Public Const SWP_NOZORDER As Long = &H4&
Public Const SWP_NOREDRAW As Long = &H8&
Public Const SWP_NOACTIVATE As Long = &H10&
Public Const SWP_FRAMECHANGED As Long = &H20&       '  The frame changed: send WM_NCCALCSIZE
Public Const SWP_SHOWWINDOW As Long = &H40&
Public Const SWP_HIDEWINDOW As Long = &H80&
Public Const SWP_NOCOPYBITS As Long = &H100&
Public Const SWP_NOOWNERZORDER As Long = &H200&     '  Don't do owner Z ordering

Public Const SWP_DRAWFRAME As Long = SWP_FRAMECHANGED
Public Const SWP_NOREPOSITION As Long = SWP_NOOWNERZORDER

Public Const LOCALE_IDATE = &H21
Public Const LOCALE_SDATE = &H1D
Public Const LOCALE_SSHORTDATE = &H1F
Public Const LOCALE_SDECIMAL = &HE
Public Const LOCALE_STHOUSAND = &HF
Public Const LOCALE_IDIGITS = &H11

Public Const API_FALSE As Long = 0&
Public Const API_TRUE As Long = 1&
Public Const WM_SETREDRAW As Long = &HB
Public Const EM_GETLINECOUNT As Long = &HBA&
Public Const WS_VSCROLL As Long = &H200000

Public Const WM_NCLBUTTONDOWN = &HA1
Public Const HTLEFT = 10
Public Const HTRIGHT = 11

' treeview messages
Public Const TV_FIRST = &H1100
Public Const TVM_HITTEST = (TV_FIRST + 17)
Public Const TVS_CHECKBOXES = &H100
Public Const GWL_STYLE = (-16)

Public Const SW_SHOWNORMAL = 1

' TVHITTESTINFO.flags value. An item's checkbox
' is in fact held in the item's state icon image.
Public Const TVHT_ONITEMSTATEICON = &H40

Public Const GWL_WNDPROC = (-4)
Public Const WM_DROPFILES = &H233
