Attribute VB_Name = "DBConnection"

Option Explicit

Private Const ERROR_BASE As Long = 1900000

Private mvarSQLConnection As ADODB.Connection
Private mvarQuerySQLConnection As ADODB.Connection

'Abstract   : Return connection to R-Web database and keep it as a singleton
Public Property Get SQLConnection() As ADODB.Connection
    
    If mvarSQLConnection Is Nothing Then
        Set mvarSQLConnection = New ADODB.Connection
    End If
    
    If mvarSQLConnection.State = adStateClosed Then
        mvarSQLConnection.Open gstrConnectionString
    End If
    
    Set SQLConnection = mvarSQLConnection
    
End Property

'Abstract   : Return connection to R-Web Query database and keep it as a singleton
Public Property Get SQLConnectionQuery() As ADODB.Connection
    
    If mvarQuerySQLConnection Is Nothing Then
        Set mvarQuerySQLConnection = New ADODB.Connection
    End If
    
    If mvarQuerySQLConnection.State = adStateClosed Then
        mvarQuerySQLConnection.Open gstrQueryConnectionString
    End If
    
    Set SQLConnectionQuery = mvarQuerySQLConnection
    
End Property

'Abstract   : Close connection to R-Web database
Public Sub CloseSQLConnection()
    
    If Not mvarSQLConnection Is Nothing Then
        If mvarSQLConnection.State <> adStateClosed Then
            mvarSQLConnection.Close
        End If
    End If
        
End Sub

'Abstract   : Close connection to R-Web Query database
Public Sub CloseSQLConnectionQuery()
    
    If Not mvarQuerySQLConnection Is Nothing Then
        If mvarQuerySQLConnection.State <> adStateClosed Then
            mvarQuerySQLConnection.Close
        End If
    End If
    
End Sub

