Attribute VB_Name = "RWEBDBUtility"
Option Explicit

Public Type Version
    Major As Integer
    Minor As Integer
    Build As Integer
End Type
'

Public Function IsRWEBDatabase(ByRef Database As SQLDMO.Database2) As Boolean
    
    Dim objTable As SQLDMO.Table
    For Each objTable In Database.Tables
        If objTable.Name = "tblAdmin" Then
            IsRWEBDatabase = True
            Exit Function
        End If
    Next objTable
    
    IsRWEBDatabase = False
    
End Function

Public Function IsRWEBDatabaseObsolete(ByRef Database As SQLDMO.Database2) As Boolean
    
    IsRWEBDatabaseObsolete = False
    
    If Not IsRWEBDatabase(Database) Then
        Exit Function
    End If
    
    Dim ver As Version
    ver = GetRWEBDatabaseVersion(Database)
    
    If ver.Major = App.Major Then
        If ver.Minor > App.Minor Then
            Exit Function
        ElseIf ver.Minor = App.Minor Then
            If ver.Build >= App.Revision Then
                Exit Function
            End If
        End If
    End If
    
    If ver.Major > App.Major Then
        Exit Function
    End If
    
    
    IsRWEBDatabaseObsolete = True
    
End Function

Public Function IsSubscriberDatabase(ByRef Server As SQLDMO.SQLServer, ByRef Database As SQLDMO.Database2) As Boolean
    
    Dim lVar As Long
    For lVar = 1 To Server.Replication.ReplicationDatabases.Count
       If Database.Name = Server.Replication.ReplicationDatabases(lVar).Name Then
         If Server.Replication.ReplicationDatabases(lVar).EnableMergePublishing = False Then
            If Server.Replication.ReplicationDatabases(lVar).MergePullSubscriptions.Count <> 0 Then
             IsSubscriberDatabase = True
             Exit Function
            End If
          End If
          Exit For
       End If
    Next lVar
    
    IsSubscriberDatabase = False
    
End Function

Public Function GetRWEBDatabaseVersion(ByRef Database As SQLDMO.Database2) As Version
    
    'Check tblAdmin content
    Dim strSQL As String, Results As SQLDMO.QueryResults
    strSQL = "Select * From tblAdmin"
    Set Results = Database.ExecuteWithResults(strSQL)
        
    Dim ver As Version
    ver.Major = Results.GetColumnLong(1, 5)
    ver.Minor = Results.GetColumnLong(1, 6)
    ver.Build = Results.GetColumnLong(1, 7)
    
    GetRWEBDatabaseVersion = ver

End Function
