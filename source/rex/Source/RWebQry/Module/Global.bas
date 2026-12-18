Attribute VB_Name = "Global"

'Module         : Global
'Abstract       : Application level variable definitions
'Author         : Dany Irawan
'Created        : June 14, 2005
'Dependency     : -
'Modifications  :

Option Explicit

Public Const USER_PERMISSION_REX As Long = 8

Public Const FORMAT_CSV As String = "CSV (Comma delimited)"
Public Const FORMAT_TAB_DELIMITED As String = "Tab delimited"
Public Const FORMAT_SPACE_DELIMITED As String = "Space delimited"
Public Const FORMAT_HTML As String = "HTML"
Public Const FORMAT_FIXED_LENGTH As String = "Fixed width"
Public Const FORMAT_XML As String = "XML"

Public Const WRITER_FILE As String = "Text File"
Public Const WRITER_CLIPBOARD As String = "Clipboard"
Public Const WRITER_EXCEL As String = "Microsoft Excel"
Public Const WRITER_WORD As String = "Microsoft Word"

Public gstrConnectionString As String       'R-Web connection string
Public gstrQueryConnectionString As String  'R-Web export module connection string
Public gstrCurrentWell As String
Public gstrUserID As String
Public gstrUserName As String
Public gstrUserGroup As String              'GENERAL, OPS, ADMIN, WELL
Public genmUnitType As UnitType

Public objDragDrop As DragDrop              'for drag and drop operations from window explorer to open dialog
Public gblnIsReadOnly As Boolean

Public gadrUnits As ADODB.Recordset

