VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IniReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mIniFile As String

Public Sub Init(ByVal INIFile As String)
    mIniFile = INIFile
End Sub

Public Function Read() As String()
    Dim oFS As Scripting.FileSystemObject
    Dim oTS As Scripting.TextStream
    Dim strHasil As String
    Dim blnSimpan As String
    Dim strRead As String
    Dim arl() As String
    Dim arlHasil() As String
    Dim intI As Integer
    
    ReDim arl(100)

    Set oFS = New Scripting.FileSystemObject
    Set oTS = oFS.OpenTextFile(mIniFile, ForReading)
    blnSimpan = False

    Dim intIndex As Integer
    intIndex = 0

    Do While Not oTS.AtEndOfStream
        strRead = oTS.ReadLine
        
        If strRead = "[Alias]" Then
            blnSimpan = True
            strRead = oTS.ReadLine
        End If
        
        If blnSimpan = True Then
            If strRead <> "" Then
                strHasil = strRead
                arl(intIndex) = strHasil
                intIndex = intIndex + 1
            End If
        End If
    Loop
    
    ReDim arlHasil(intIndex - 1)
    For intI = 0 To intIndex - 1
        arlHasil(intI) = arl(intI)
    Next
    Read = arlHasil
    
End Function

