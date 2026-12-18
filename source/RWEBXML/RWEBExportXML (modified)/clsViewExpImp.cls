VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsViewExpImp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const XML_FILE_DELIMITER As String = "{19132E99-A483-4e99-8874-5E2719EE9F75}"
Private Const cTmpFile1 As String = "{C93DD523-49F4-416c-93CC-782FA490947B}.xml"
Private Const cTmpFile2 As String = "{3B0703F3-D898-46a7-9B93-E9390B93D8F6}.xml"
    
Public XMLFile1 As String
Public XMLFile2 As String

Private WithEvents exporter As PE_Exporter_Component.COM_ViewExporter
Attribute exporter.VB_VarHelpID = -1
Private WithEvents importer As PE_Exporter_Component.COM_ViewImporter
Attribute importer.VB_VarHelpID = -1

Private intTotalRowExported As Long
Private intTotalRowImported As Long


Public ExportedDataRows As Long

Public Function ExportViewData() As String

Dim FSO As New Scripting.FileSystemObject
Dim objTS As Scripting.TextStream
Dim strXML As String
Dim filePath As String

    On Error GoTo errhandler

    intTotalRowExported = 0
    ExportedDataRows = 0

    'temporary file
    filePath = App.Path & "\" & XML_FILE_DELIMITER & ".xml"
    
    Set exporter = New PE_Exporter_Component.COM_ViewExporter
    
    If exporter.Execute(cnRweb.ConnectionString, filePath, False) Then
        Set objTS = FSO.OpenTextFile(filePath, IOMode.ForReading)
        strXML = XML_FILE_DELIMITER & vbCrLf & objTS.ReadAll
        objTS.Close
    End If
    
    Set objTS = Nothing
    
    FSO.DeleteFile filePath, True
    Set FSO = Nothing
    
    nExportedDataRows = nExportedDataRows + intTotalRowExported
    
    
    ExportViewData = strXML

exitfunction:

    Set FSO = Nothing
    Set objTS = Nothing

    Exit Function

errhandler:
    modLogFile.AddToErrorLog "Number " + Err.Number + ", error when exporting view data"
    Resume exitfunction

End Function

Public Sub PreBeginImport(Optional ByVal strFile2Import As String = "")

    ' ##Split original files into 2 files that is (1)original XML File and (2)view XML file
    '   notes:  * the 2nd file was created by PE View Exporter (.NET)
    '           * this method only splitting file, not doing the import process
    
    
    On Error GoTo errhandler
    
    Dim FSO As Scripting.FileSystemObject
    Dim objTS As Scripting.TextStream
    Dim tmpFile1 As String
    Dim tmpFile2 As String
    Dim strAllXMLText As String
    Dim strXMLText() As String
    
    XMLFile1 = App.Path & "\" & cTmpFile1    'original XML file
    XMLFile2 = App.Path & "\" & cTmpFile2    'view XML file

    Set FSO = New Scripting.FileSystemObject

    Set objTS = FSO.OpenTextFile(strFile2Import, ForReading)
    strAllXMLText = objTS.ReadAll
    objTS.Close

    'check if view XML file is exist
    If InStr(1, strAllXMLText, XML_FILE_DELIMITER) = 0 Then
        XMLFile1 = strFile2Import
        Exit Sub
    End If

    strXMLText = Split(strAllXMLText, XML_FILE_DELIMITER & vbCrLf)
    
    If Len(strXMLText(0)) > 0 Then
        Set objTS = FSO.OpenTextFile(XMLFile1, ForWriting, True)
        objTS.WriteLine strXMLText(0)
        objTS.Close
    End If
    
    If UBound(strXMLText) > 0 Then
        If Len(strXMLText(1)) > 0 Then
            Set objTS = FSO.OpenTextFile(XMLFile2, ForWriting, True)
            objTS.WriteLine strXMLText(1)
            objTS.Close
        End If
    End If
    
exitsub:
    Set FSO = Nothing
    Set objTS = Nothing
    
    Exit Sub
    
errhandler:
    modLogFile.AddToErrorLog "Number " + Err.Number + ", error when processing view data"
    Resume exitsub
    
End Sub


Public Sub ImportViewData(Optional allowUpdate As Boolean = False)
Dim FSO As New Scripting.FileSystemObject
Dim objTS As Scripting.TextStream
Dim strXML As String
Dim filePath As String

    intTotalRowImported = 0
    ExportedDataRows = 0
    
    'if file not splitted, no view to import
    If InStr(1, XMLFile1, cTmpFile1) = 0 Then Exit Sub
    
    Set importer = New PE_Exporter_Component.COM_ViewImporter
    
    importer.Execute cnRweb.ConnectionString, XMLFile2, allowUpdate
    
    Set FSO = New Scripting.FileSystemObject
    FSO.DeleteFile XMLFile1, True
    FSO.DeleteFile XMLFile2, True
    Set FSO = Nothing
    
End Sub


Private Sub exporter_Processed(ByVal sender As Variant, ByVal e As PE_Exporter_Component.ProcessingEventArgs)
    intTotalRowExported = intTotalRowExported + e.TotalRows
End Sub

Private Sub exporter_Processing(ByVal sender As Variant, ByVal e As PE_Exporter_Component.ProcessingEventArgs)
    'intTotalRowExported = intTotalRowExported + e.RowAffected
End Sub

Private Sub importer_Processed(ByVal sender As Variant, ByVal e As PE_Exporter_Component.ProcessingEventArgs)
'
End Sub

Private Sub importer_Processing(ByVal sender As Variant, ByVal e As PE_Exporter_Component.ProcessingEventArgs)
    'intTotalRowImported = intTotalRowImported + e.TotalRows
    If e.Success Then
        modMain.lngSuperRowCount = modMain.lngSuperRowCount + e.RowProcessed
        modImpExp.nExportedDataRows = modImpExp.nExportedDataRows + e.RowProcessed
        
        If e.Insert Then
            modImpExp.nInserted = modImpExp.nInserted + e.RowAffected
        Else
            modImpExp.nUpdated = modImpExp.nUpdated + e.RowAffected
        End If
    Else
        modImpExp.nErrors = modImpExp.nErrors + e.RowAffected
    End If

End Sub
