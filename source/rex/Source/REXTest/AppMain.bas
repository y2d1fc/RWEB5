Attribute VB_Name = "AppMain"
Option Explicit

Public strREXConnection As String

Public Sub Main()
    
    
    On Error GoTo ErrorHandler
    Dim objQry As PDSIQry.QueryExport
    
    Dim frm As frmDlgDB
    Set frm = New frmDlgDB
    
    Dim blnKeepGoing As Boolean
    blnKeepGoing = True
    
    While blnKeepGoing
        With frm
            .ShowRWebDefault = False
            .Show vbModal
            If Not .IsCancel Then
                On Error Resume Next
                Set objQry = New PDSIQry.QueryExport
                objQry.InitByUserName .RWebConnectionString, .REXConnectionString, .UserName, .Password, .UnitType, .CurrentWell
                If Err.Number = 0 Then
                    blnKeepGoing = False
                    frmMain.QueryExport = objQry
                    frmMain.Show
                Else
                    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
                    Err.Clear
                End If
            Else
                blnKeepGoing = False
            End If
        End With
    Wend
    
    'Set objQry = Nothing
    Unload frm
    Set frm = Nothing
    
    
     Exit Sub
    
ErrorHandler:

    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub
