Attribute VB_Name = "Program"
Option Explicit



Public Sub Main()
    
    Const sAppShortName = "R-WEB SQL"
    App.Title = sAppShortName
    modSettingsFile.OpenSettingsRS
    
    'Get connection string
    Dim strConnectionString As String
    strConnectionString = modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Connection String", "")
    
    'Get User set id
    Dim intUserSet As Integer
    intUserSet = CInt(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UserSet", 1))
    
    
    'Get unit system
    Dim strUnitSystem As String
    strUnitSystem = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "UnitsOfMeasure"))
    
    'Get selected hole
    Dim strHoleId As String
    strHoleId = CStr(modSettingsFile.GetSettingFromRS(sAppShortName, "Settings", "Current Hole"))
    'Start connector
    
    Dim objMngr As LogManager
    Set objMngr = New LogManager
    
    objMngr.Init strConnectionString, strUnitSystem, intUserSet
    objMngr.ShowDialog strHoleId
    
End Sub

