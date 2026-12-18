Attribute VB_Name = "Global"
Option Explicit

Public gstrConnectionString As String       'R-Web connection string
Public gstrQueryConnectionString As String  'R-Web export module connection string
Public gstrCurrentWell As String
Public gstrUserID As String
Public gstrUserName As String
Public gstrUserGroup As String              'GENERAL, OPS, ADMIN, WELL
Public genmUnitType As UnitType

Public Const gintDialogTemplateType As Integer = 2
