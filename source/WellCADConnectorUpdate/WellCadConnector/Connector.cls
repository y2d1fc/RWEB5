VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Connector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private strConnectionString As String
Private strHoleId As String
Private objLogManager As LogManager

Private Property Get LogManager() As LogManager

    If objLogManager Is Nothing Then
        Set objLogManager = New LogManager
    End If
    
End Property

Public Sub Init(ByVal ConnectionString As String, ByVal ProgramFolder As String)
    
    strConnectionString = ConnectionString
   ' strHoleId = HoleId
    
End Sub

'Return all available templates in R-WEB program files folder
Public Function GetTemplates() As String()
    
    ' get all file with extension .WCL
    Dim strFiles(0 To 5) As String
    
    ' Return value
    GetTemplates = strFiles
    
End Function

'Use case
'User click on "Generate Log" button
'If there is more than one template, the software should show dialog and let user select his template of choice
'(Actually template is not really a template but a final result of well log)
'User will also be given a chance to select LAS file to display data
'(We have two scenarios here: using built in LAS import or parse it using RWEB's and generate log from it)
'
Public Sub GenerateLog(ByVal Template As String, ByVal HoleId As String, ByVal LasFile As String)
    
    LogManager.Init Template
    
    'Get all available titles
    Dim strLogTitles() As String
    strLogTitles = LogManager.GetLogTitles()
    
    'Iterate through all titles and generate log if it can be found
    Dim intFrom As Integer, intTo As Integer
    intFrom = LBound(strLogTitles)
    intTo = UBound(strLogTitles)
    
    Dim i As Integer
    Dim objLog As WellCAD.Log
    Dim objLogGen As LogGenerator
    For i = intFrom To intTo
        Set objLog = LogManager.GetLogByTitle(strLogTitles(i))
        If Not objLog Is Nothing Then
            Set objLogGen = LogManager.CreateLogGenerator(strLogTitles(i))
            objLogGen.GenerateLog objLog
        End If
    Next i
    
End Sub
