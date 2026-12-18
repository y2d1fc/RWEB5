Attribute VB_Name = "modMain"
Option Explicit

Public Const MESSAGE_BOX_CAPTION As String = "R-Web Query/Export Module"

Public gstrConnectionString As String       'R-Web connection string
Public gstrQueryConnectionString As String  'R-Web export module connection string

Public Sub Main()
    
    Dim frm As frmDlgDB
    Set frm = New frmDlgDB
    
    frm.Show
    
    Set frm = Nothing
    
End Sub
