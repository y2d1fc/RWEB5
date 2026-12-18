Attribute VB_Name = "modMain"
Option Explicit

Public Const MESSAGE_BOX_CAPTION As String = "REX Demo"
Public objQry As PDSIQry.QueryExport

Public Sub Main()
    
    On Error GoTo ErrorHandler
    
    Dim frm As frmDlgDB
    Set frm = New frmDlgDB
    
    Dim blnKeepGoing As Boolean
    blnKeepGoing = True
    
    While blnKeepGoing
        With frm
            .ShowRWebDefault = True
            .Show vbModal
            If Not .IsCancel Then
                On Error Resume Next
                Set objQry = New PDSIQry.QueryExport
                objQry.InitByUserName .RWebConnectionString, .REXConnectionString, .UserName, .Password, .UnitType, .CurrentWell
                If Err.Number = 0 Then
                    blnKeepGoing = False
                    Form1.QueryExport = objQry
                    Form1.Show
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

