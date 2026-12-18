Attribute VB_Name = "AppMain"
Option Explicit

Public Sub Main()

    On Error GoTo ErrorHandler
    
    Dim frm As frmDlgDB
    Set frm = New frmDlgDB
    With frm
        .ShowRWebDefault = False
        .Show vbModal
        If Not .IsCancel Then
            Dim objQry As PDSIQry.QueryExport
            Set objQry = New PDSIQry.QueryExport
            objQry.InitByUserName .RWebConnectionString, .REXConnectionString, .UserName, .Password, .UnitType, .CurrentWell
            Dim objUserManager As UserManager
            Set objUserManager = objQry.GetUserManager()
            Dim objUser As PDSIQry.User
            Set objUser = objUserManager.GetUserByName(.UserName, .Password)
            gstrUserID = objUser.UserID
            gstrConnectionString = .RWebConnectionString
            gstrQueryConnectionString = .REXConnectionString
            frmConsole.QueryExport = objQry
            frmConsole.Show
        End If
    End With
    
    Exit Sub
    
ErrorHandler:

    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    On Error GoTo ErrorHandler
    With frm
        .ShowRWebDefault = False
        .Show vbModal
    End With
    
End Sub
