Attribute VB_Name = "DBConnection"
Option Explicit

Private mvarSQLConnection As ADODB.Connection
Private mvarQuerySQLConnection As ADODB.Connection

Public Property Get SQLConnection() As ADODB.Connection

    If mvarSQLConnection Is Nothing Then
        Set mvarSQLConnection = New ADODB.Connection
    End If

    If mvarSQLConnection.State = adStateClosed Then
        mvarSQLConnection.Open gstrConnectionString
    End If

    Set SQLConnection = mvarSQLConnection

End Property

Public Property Get SQLConnectionQuery() As ADODB.Connection

    If mvarQuerySQLConnection Is Nothing Then
        Set mvarQuerySQLConnection = New ADODB.Connection
    End If

    If mvarQuerySQLConnection.State = adStateClosed Then
        mvarQuerySQLConnection.Open gstrQueryConnectionString
    End If

    Set SQLConnectionQuery = mvarQuerySQLConnection

End Property
