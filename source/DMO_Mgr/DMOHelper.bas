Attribute VB_Name = "DMOHelper"
Option Explicit

Public Function IsReplicatedDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2) As Boolean
    
    Dim obj As SQLDMO.ReplicationDatabase
    For Each obj In Server.Replication.ReplicationDatabases
        If obj.Name = Database.Name Then
            If obj.MergePublications.Count <> 0 Then
                IsReplicatedDatabase = True
                Exit Function
            End If
        End If
    Next obj
    
    IsReplicatedDatabase = False

End Function

Public Function GetReplicationTable2(ByRef Database As SQLDMO.ReplicationDatabase2, ByRef TableName As String) As SQLDMO.ReplicationTable2
    
    Dim objTable As SQLDMO.ReplicationTable2
    For Each objTable In Database.ReplicationTables
        If UCase$(Trim$(objTable.Name)) = UCase$(Trim$(TableName)) Then
            Set GetReplicationTable2 = Database.ReplicationTables(TableName)
            Exit Function
        End If
    Next objTable
    
End Function

Public Function GetReplicationDatabase2(ByRef Server As SQLDMO.SQLServer2, ByRef DatabaseName As String) As SQLDMO.ReplicationDatabase2
    
    Set GetReplicationDatabase2 = Server.Replication.ReplicationDatabases(DatabaseName)
    
End Function

Public Sub AddReplicationColumn(ByRef Table As SQLDMO.ReplicationTable2, ByRef ColumnName As String, ByRef DataType As String)
    
    Table.ReplicationAddColumn ColumnName, DataType, "all"
    
End Sub

Public Function IsColumnExistInReplicationTable(ByRef Table As SQLDMO.ReplicationTable2, ByRef ColumnName As String) As Boolean
    
    Dim objColumn As SQLDMO.Column2
    For Each objColumn In Table.Columns
        If UCase$(Trim$(objColumn.Name)) = UCase$(Trim$(ColumnName)) Then
            IsColumnExistInReplicationTable = True
            Exit Function
        End If
    Next objColumn
    
    IsColumnExistInReplicationTable = False
    
End Function

Public Function MakeOleDBConnectionString(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2) As String
Dim sConn As String  'AS-20150916, add feature if no database is supplied

   sConn = "Provider=SQLOLEDB;Data Source=" + Server.Name + ";User ID=" + Server.Login + ";Password=" + Server.Password + ";"
   If Not Database Is Nothing Then
      sConn = sConn & "Initial Catalog=" + Database.Name
   End If
   MakeOleDBConnectionString = sConn
    
End Function
