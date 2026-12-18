VERSION 5.00
Begin VB.Form Start 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "WellCAD Connector Test"
   ClientHeight    =   1755
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   4095
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   645
      Left            =   990
      TabIndex        =   0
      Top             =   570
      Width           =   2085
   End
End
Attribute VB_Name = "Start"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    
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
