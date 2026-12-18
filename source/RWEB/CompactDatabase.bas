Attribute VB_Name = "DAOCompactDatabase"
Option Explicit
Sub CloseDatabases()
On Error GoTo CloseDatabases_err

  Dim ws As DAO.Workspace
  Dim db As DAO.Database
  Dim rs As DAO.Recordset


  For Each ws In DAO.DBEngine.Workspaces
    For Each db In ws.Databases
      For Each rs In db.Recordsets
        rs.Close
        Set rs = Nothing
      Next
      db.Close
      Set db = Nothing
    Next
    ws.Close
    Set ws = Nothing
  Next



CloseDatabases_exit:
  Exit Sub

CloseDatabases_err:
  MsgBox "error " & Err.Number & " from CloseDatabases: " & Err.Description
  Resume CloseDatabases_exit
  

End Sub

Public Sub CompactDatabase(txtbox As Control)
On Error GoTo err_handler

'variables required
 Dim r As Long
 Dim hFile As Long
 Dim fName As String
 Dim NextFile As String
 Dim dbWell As XArrayDB
 Dim i As Integer, n As Integer
 Dim curpath As Variant
 
 
'structures required
 Dim OFS As OFSTRUCT
 Dim SYS_TIME As SYSTEMTIME
 Dim FT_CREATE As FILETIME
 Dim FT_ACCESS As FILETIME
 Dim FT_WRITE As FILETIME
 Dim NEW_TIME As FILETIME
 Dim BLK_TIME As FILETIME
 
'###### take out when debugged!
' Dim sdbpathname As String
' sdbpathname = App.Path & "\Well.mdb"
'######
  Screen.MousePointer = vbHourglass
 
'Get file names and dates of compacted databases
'Get the next available in sequence 001 to 009
'If none available, delete the oldest one

 Set dbWell = New XArrayDB
 dbWell.ReDim 1, 0, 0, 4
 
 
 ChDir App.Path
 
    
 For i = 1 To 10
 
'  assign the filename
   fName = App.Path & "\Well." & Format(i, "000")
 
   If Dir(fName) <> "" Then
 
     dbWell.AppendRows
   
'    open the file
     hFile = OpenFile(fName, OFS, OF_READWRITE)

'    get the FILETIME info for the created,
'    accessed and last write info
     r = GetFileTime(hFile, FT_CREATE, FT_ACCESS, FT_WRITE)

     dbWell(i, 0) = Mid(fName, InStr(fName, "Well"))
     dbWell(i, 1) = Format(GetLocalFileDateTime(FT_CREATE), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 2) = Format(GetLocalFileDateTime(FT_ACCESS), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 3) = Format(GetLocalFileDateTime(FT_WRITE), "dd-Mmm-yy HH:mm:ss")
     dbWell(i, 4) = fName
     
          
'    close the file
     r = CloseHandle(hFile)
    
   Else
     NextFile = fName
     Exit For
   End If
  
   n = i
   
 Next
 
 dbWell.QuickSort 1, dbWell.UpperBound(1), 2, XORDER_ASCEND, XTYPE_DATE
 
' For i = 1 To dbWell.UpperBound(1)
'   Debug.Print dbWell(i, 0); ", "; dbWell(i, 1); ", "; dbWell(i, 2); ","; dbWell(i, 3)
' Next
 
 If n = 10 Then
' find oldest file and overwrite
  NextFile = dbWell(1, 4)
 End If
 
 txtbox.Text = NextFile
 DoEvents
 
 If Dir(NextFile) <> "" Then Kill NextFile


 CloseDatabases
 
'This statement creates a compact version of the
'current well database
 DAO.DBEngine.OpenDatabase sdbpathname, True
 
 DAO.DBEngine.CompactDatabase sdbpathname, NextFile
 Kill sdbpathname
 FileCopy NextFile, sdbpathname
 Screen.MousePointer = 0
 Unload frmCompact


CloseDatabases_exit:
  Exit Sub

err_handler:
  If Err.Number = 3356 Then
    MsgBox "Database currently opened by another user. " _
      & Chr(13) & "Routine backup deferred until next program execution", vbInformation + vbOKOnly
    Unload frmCompact
    Err.Clear
    Exit Sub
  Else
    MsgBox "error " & Err.Number & " from CloseDatabases: " & Err.Description, vbExclamation + vbOKOnly
    App.LogEvent Now() & ": error " & Err.Number & " from CloseDatabases: " & Err.Description
    Resume CloseDatabases_exit
  End If
End Sub

