Attribute VB_Name = "Current"
Option Explicit

'to localize current information that can be accessed from anywhere.
'this structure is easier to read

Type tWell
   ID As String
   Name As String
   Type As String
   HoleID As String
   ElevationCode As String
End Type

Type tProject
   ID As String
   Name As String
   UTMZone As Boolean
   GridName As String
End Type

Public Well As tWell
Public Project As tProject

Public Sub Clear()
   With Well
      .ID = ""
      .Name = ""
      .Type = ""
      .HoleID = ""
   End With
   
   With Project
      .ID = ""
      .Name = ""
      .UTMZone = True
      .GridName = ""
   End With
End Sub


Private Sub test()
   'Current.Well.Name
End Sub
