Attribute VB_Name = "modLogFile"
Option Explicit

'==========================================================================
'Module: modLogFile
'Creation Date: 29 March 2006
'Created by: Rob Francis
'Description: The subroutines in this module all deal with handling the
'log file, including opening, closing, adding, etc. Most properties will
'be publically accessible and available to other parts of the program to
'provide a clean method of handling logs.
'
'Most routines were originally written by Mike McPheat but have been
'modified and ported to this separate module.
'
'Modified April 20 2006
'Modified by: Rob Francis
'Modifications:
'* Added a new function for returning the log file path
'* Now using the system temp folder and a folder called RWEBXML
'* Added FileSystemObjects for INSERT and UPDATE
'* Removed unused/obsolete variables
'* Renamed some of the variables to conform to a standard
'* Modified most of the existing procedures to handle the new multiple log
'file format.
'
'==========================================================================

'Variables for the error log file
Private mErrorLogFile As String
Private oFSError As Scripting.FileSystemObject
Private oTSErrorLog As Scripting.TextStream

'Variables for the insert log file
Private mInsertLogFile As String
Private oFSInsert As Scripting.FileSystemObject
Private oTSInsertLog As Scripting.TextStream

'Variables for the update log file
Private mUpdateLogFile As String
Private oFSUpdate As Scripting.FileSystemObject
Private oTSUpdateLog As Scripting.TextStream


'==========================================================================
'PrepareAndReturnLogFile
'Desc: Prepares the folder location for the log file if it does not exist
'and returns the full path to the file.
'==========================================================================
Public Function PrepareAndReturnLogFile(ByVal strFileName As String) As String
Dim objFS As New FileSystemObject
Dim strPath As String

    'Standard place for a log file that is frequently overwritten
    'is the user's temp directory given to us by the Windows system OS.
    strPath = Environ("TEMP")
    strPath = strPath & "\RWEBXML"
    
    'Check if the folder exists
    If objFS.FolderExists(strPath) = False Then
        objFS.CreateFolder (strPath)
    End If
    
    'Return the full path and filename
    PrepareAndReturnLogFile = strPath & "\" & strFileName
    
    'Cleanup
    ReleaseObject objFS
End Function


'==========================================================================
'InitImportLogFile
'Desc: Open the text file for writing to the log
'Returns True if successful, otherwise False.
'==========================================================================
Public Function InitImportLogFile(ByVal strLogType As String) As Boolean
Dim strFileName As String
Dim blnSuccess As Boolean
    On Error GoTo err_handler
    
    'Get the filename and full path of the log file.
    Select Case strLogType
        Case "ERROR"
            strFileName = "Error.txt"
            mErrorLogFile = PrepareAndReturnLogFile(strFileName)
        Case "INSERT"
            strFileName = "Insert.txt"
            mInsertLogFile = PrepareAndReturnLogFile(strFileName)
        Case "UPDATE"
            strFileName = "Update.txt"
            mUpdateLogFile = PrepareAndReturnLogFile(strFileName)
    End Select
    
    'Check that a valid log type has been passed before trying to open that file.
    If strFileName = "" Then
        blnSuccess = False
    Else
        'Create the new log file or open it if existing
        Select Case strLogType
            Case "ERROR"
                Set oFSError = New Scripting.FileSystemObject
                Set oTSErrorLog = oFSError.OpenTextFile(mErrorLogFile, ForWriting, True)
            Case "INSERT"
                Set oFSInsert = New Scripting.FileSystemObject
                Set oTSInsertLog = oFSInsert.OpenTextFile(mInsertLogFile, ForWriting, True)
            Case "UPDATE"
                Set oFSUpdate = New Scripting.FileSystemObject
                Set oTSUpdateLog = oFSUpdate.OpenTextFile(mUpdateLogFile, ForWriting, True)
                'Add an RTF string at the top
                AddToUpdateLog "{\rtf1\ansi\ansicpg1252\deff0\deflang1033{\fonttbl{\f0\fswiss\fcharset0 Arial;}}{\colortbl ;\red0\green0\blue255;}{\*\generator Msftedit 5.41.15.1507;}\viewkind4\uc1\pard\f0\fs20 "
        End Select
    End If

exit_me:
    InitImportLogFile = blnSuccess
    Exit Function
   
err_handler:
    blnSuccess = False
    Resume exit_me
End Function



'==========================================================================
'AddToErrorLog
'Desc: Add a message to the log text file
'==========================================================================
Public Sub AddToErrorLog(sMsg As String)
   On Error GoTo err_handler

   If (oFSError Is Nothing) Or (oTSErrorLog Is Nothing) Then
      InitImportLogFile ("ERROR")
   End If
   
   oTSErrorLog.WriteLine sMsg

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'AddToInsertLog
'Desc: Add a message to the log text file
'==========================================================================
Public Sub AddToInsertLog(sMsg As String)
   On Error GoTo err_handler

   If (oFSInsert Is Nothing) Or (oTSInsertLog Is Nothing) Then
      InitImportLogFile ("INSERT")
   End If
   
   oTSInsertLog.WriteLine sMsg

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'AddToUpdateLog
'Desc: Add a message to the log text file
'==========================================================================
Public Sub AddToUpdateLog(sMsg As String)
   On Error GoTo err_handler

   If (oFSUpdate Is Nothing) Or (oTSUpdateLog Is Nothing) Then
      InitImportLogFile ("UPDATE")
   End If
   
   oTSUpdateLog.WriteLine sMsg

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'FinishErrorLog
'Desc: Close the text file for writing to the log
'==========================================================================
Public Sub FinishErrorLog()
   On Error GoTo err_handler

   If Not (oTSErrorLog Is Nothing) Then
      oTSErrorLog.Close
   End If
   
exit_sub:
   ReleaseObject oTSErrorLog
   ReleaseObject oFSError
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'FinishInsertLog
'Desc: Close the text file for writing to the log
'==========================================================================
Public Sub FinishInsertLog()
   On Error GoTo err_handler

   If Not (oTSInsertLog Is Nothing) Then
      oTSInsertLog.Close
   End If
   
exit_sub:
   ReleaseObject oTSInsertLog
   ReleaseObject oFSInsert
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'FinishUpdateLog
'Desc: Close the text file for writing to the log
'==========================================================================
Public Sub FinishUpdateLog()
   On Error GoTo err_handler

    'Add the closing RTF string
    AddToUpdateLog "\par}"
    
   If Not (oTSUpdateLog Is Nothing) Then
      oTSUpdateLog.Close
   End If
   
exit_sub:
   ReleaseObject oTSUpdateLog
   ReleaseObject oFSUpdate
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'==========================================================================
'GetLogFileName
'Desc: Return the path and filename of the log file
'==========================================================================
Public Function GetLogFileName(ByVal strLogType As String) As String
Dim strResult As String

    Select Case strLogType
        Case "ERROR": strResult = mErrorLogFile
        Case "INSERT": strResult = mInsertLogFile
        Case "UPDATE": strResult = mUpdateLogFile
    End Select
    
    'Return the result
    GetLogFileName = strResult
End Function
