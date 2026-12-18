Attribute VB_Name = "Database"
Option Explicit

Public ConnectionString As String

Private adcMain As ADODB.Connection

Public Property Get Connection() As ADODB.Connection
    
    If adcMain Is Nothing Then
        Set adcMain = New ADODB.Connection
    End If
    
    If adcMain.State = adStateClosed Then
        If Trim$(ConnectionString) = "" Then
            Err.Raise 100, "Database", "Connection string is not available."
        End If
        adcMain.Open ConnectionString
    End If
    
    Set Connection = adcMain
    
End Property

Public Sub CloseConnection()
    
    If Not adcMain Is Nothing Then
        If adcMain.State <> adStateClosed Then
            adcMain.Close
        End If
        Set adcMain = Nothing
    End If
    
End Sub

