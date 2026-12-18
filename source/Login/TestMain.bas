Attribute VB_Name = "TestMain"
Option Explicit

Public objFacade As clsSecurityFacade
Public ConnectionString As String
'

Public Sub Main()
    
    COMUtility.RegisterComponent App.Path & "\PDSISecurity2.dll"
    
    Dim frm As frmDlgDB
    Set frm = New frmDlgDB
    frm.Show vbModal
    
    If frm.IsCancel Then
        Exit Sub
    End If
    
    ConnectionString = frm.RWEBConnectionString
    Set frm = Nothing
    
    'initialize business object
    Set objFacade = New clsSecurityFacade
    objFacade.Init ConnectionString
    objFacade.ReportFolder = "C:\Jawasoft\RWEB_5_11\Reports"
    objFacade.RWebVersion = "5.11.1"
    
    Dim frmTest As frmSecurityTest
    Set frmTest = New frmSecurityTest
    frmTest.Show vbModal
    
End Sub


