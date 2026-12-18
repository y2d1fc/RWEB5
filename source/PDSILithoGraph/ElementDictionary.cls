VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ElementDictionary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Dim sFilename As String
Dim adr As ADODB.Recordset
Dim sConnectionString As String
Dim sDefaultFolder As String

Private m_dibCollection As c32bppDIBCollection

Public Property Let ConnectionString(ByVal vData As String)
   sConnectionString = vData
End Property
Public Property Get ConnectionString() As String
    ConnectionString = sConnectionString
End Property

Friend Property Get DibCollection() As c32bppDIBCollection
   Set DibCollection = m_dibCollection
End Property

Private Sub constructDIBCollection(Data As ADODB.Recordset)
'create collection of DIB object that already loaded with image data
'so, we don't need to load each image data in every drawing process
   If Not m_dibCollection Is Nothing Then
      Set m_dibCollection = Nothing
   End If
   
   Set m_dibCollection = New c32bppDIBCollection
   If Not Data Is Nothing Then
      If Data.RecordCount > 0 Then
         Data.MoveFirst
         Do While Not Data.EOF
            m_dibCollection.Add Data("Code"), Data("Image").Value
            Data.MoveNext
         Loop
      End If
   End If
End Sub


Public Function LoadFromFile(ByVal sFile As String) As Boolean
'load dictionary recordset based on dictionary file (*.ltd)

    On Error GoTo err_handler
    
    sFilename = sFile
    
    If Trim(sFilename) = "" Then
        Exit Function
    End If
    
    If Dir(sFilename) = "" Then
        Exit Function
    End If
    
    Set adr = New ADODB.Recordset
    adr.Open sFile, , , , adCmdFile
    adr.Sort = "Code"
    If (adr.Fields.Count = 4) Then
       IsOldVersion = True
    Else
       adr.Filter = "ImageType = 'E'"
       IsOldVersion = False
    End If
    updateElementDescription
    
    constructDIBCollection adr
    
    LoadFromFile = True
    
exit_function:
    Exit Function
    
err_handler:
    Dim lErrNum As Long
    Dim sErrDesc As String
    
    lErrNum = Err.Number
    sErrDesc = Err.Description
    
    If lErrNum = -2147467259 Then
        Dim fso As New FileSystemObject
        
        'fso.CopyFile sFilename, sFilename & ".corrupted", True
        'fso.DeleteFile sFilename
    
        sErrDesc = sErrDesc & vbNewLine & vbNewLine
        sErrDesc = sErrDesc & "Your lithology dictionary was corrupted. Please contact R-WEB support to report this problem."
        sErrDesc = sErrDesc & vbNewLine & "Filename: " & sFilename
    End If
    
    LogError lErrNum, sErrDesc, "LithoDictionary" & ".copyRecordset"
    Resume exit_function
    
End Function

Public Function LoadFromFolder(ByVal sFolder As String) As Boolean
'load dictionary recordset based on images in a folder
'images must be named based on r-web's lithology code

    On Error GoTo err_handler
    
    Dim objFolder As Folder
    Dim objFiles As Files
    Dim objFile As File

    Dim iCode As Integer
    Dim iOrderNumber As Integer
    Dim sImgName As String
    Dim img() As Byte

    Dim fso As New FileSystemObject

    Me.Clear

    Set objFolder = fso.GetFolder(sFolder)
    
    If Not objFolder Is Nothing Then
        Set objFiles = objFolder.Files
        For Each objFile In objFiles
            If UCase(Right(objFile.Name, 3)) = "PNG" Then
                
                sImgName = Left(objFile.Name, InStr(1, objFile.Name, ".") - 1)
                If IsNumeric(sImgName) Then
                    iCode = CInt(sImgName)
                    iOrderNumber = iCode
                    'img = ReadFile(objFile.path)
                    
                    AddImage iCode, iOrderNumber, objFile.path
                End If
            End If
        Next
        
    End If
    
    updateElementDescription
    
    constructDIBCollection adr
    
    adr.Sort = "Code"
    
    'sFilename = App.path & "\default.ltd"
    LoadFromFolder = True
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "LithoDictionary.LoadFromFolder"
    Resume exit_function
    
End Function

Public Property Let DefaultFolder(Value As String)
    sDefaultFolder = Value
End Property

Public Property Get DefaultFolder() As String
    DefaultFolder = sDefaultFolder
End Property

Public Function Edit() As Boolean
    Dim F As New frmEditDictionary
    Dim ret As Boolean
    
    F.DefaultFolder = IIf(Trim(sDefaultFolder) = "", App.path, sDefaultFolder)
    ret = F.EditElementDictionary(Me)
    
    If ret Then
      'reload dictionary
      constructDIBCollection adr
    End If
    
    Edit = ret
End Function

Public Function Save(Optional ByVal sFile As String, Optional ByVal isForceSave As Boolean = False) As Boolean
    If Trim(sFile) = "" Then sFile = sFilename
    
    If Dir(sFile) <> "" Then
        If isForceSave Then
            Kill sFile
        Else
            If MsgBox("File " & sFilename & " is already exist, replace?", vbQuestion + vbYesNo) = vbYes Then
                Kill sFile
            Else
                Exit Function
            End If
        End If
    End If
    
    adr.Filter = adFilterNone
    cleanNoImageData
    adr.Save sFile, adPersistADTG
    
    sFilename = sFile
    Save = True
End Function

Private Sub cleanNoImageData()
'remove every record that has no image
'so only records with image will be saved

    If Not adr Is Nothing Then
        If adr.RecordCount > 0 Then
            adr.MoveFirst
            Do While Not adr.EOF
                If CStr(adr("Image")) = "" Then
                    adr.Delete
                End If
                adr.MoveNext
            Loop
        End If
    End If
End Sub

Public Function Clear() As Boolean
    sFilename = ""
    If Not adr Is Nothing Then
        If adr.State = adStateOpen Then
            adr.Close
        End If
    End If
    Set adr = createDictionaryRecordset()
End Function

'Public Function Add(iCode As Integer, iOrderNumber As Integer, aImgData() As Byte) As Boolean
'    If Not adr Is Nothing Then
'        If adr.State = adStateOpen Then
'            adr.AddNew
'            adr("Code") = iCode
'            adr("OrderNumber") = iOrderNumber
'
'            Dim saImgData As String
'            saImgData = aImgData
'            'adr("Image") = saImgData
'            'adr.Fields("Image").AppendChunk aImgData
'
'
'
'            adr.Update
'        End If
'    End If
'
'    Add = True
'End Function

Friend Function AddImage(iCode As Integer, iOrderNumber As Integer, filePath As String) As Boolean
    If Not adr Is Nothing Then
        If adr.State = adStateOpen Then
            adr.AddNew
            adr("Code") = iCode
            adr("OrderNumber") = iOrderNumber
            
            FileToBlob filePath, adr("Image"), 16384
            
            adr.Update
        End If
    End If
    
    AddImage = True

End Function


'Public Function Update(lid As LithoImageData) As Boolean
'    If Not adr Is Nothing Then
'        If adr.State = adStateOpen Then
'            adr.Filter = "Code=" & lid.code
'            If Not adr.EOF Then
'                adr("Image") = lid.Image
'                adr.Update
'            End If
'            adr.Filter = adFilterNone
'        End If
'    End If
'
'    Update = True
'End Function

Friend Property Get FileName() As String
    FileName = sFilename
End Property

Friend Property Set Items(Value As ADODB.Recordset)
    Set adr = Value
End Property
Public Property Get Items() As ADODB.Recordset
    Set Items = adr
End Property

Public Function GetItem(code As Integer) As LithoImageData
    Dim lid As LithoImageData

    If Not adr Is Nothing Then
        If adr.State = adStateOpen Then
            adr.Filter = "Code=" & code
            If Not adr.EOF Then
                Set lid = New LithoImageData
                populateRecordsetToLID adr, lid
            End If
            adr.Filter = adFilterNone
        End If
    End If

    Set GetItem = lid
End Function

Public Function SaveLithoImageToFile(lithoCode As Integer, path As String) As Boolean
    Dim adrClone As ADODB.Recordset
    Set adrClone = adr.Clone
    adrClone.Filter = "Code=" & lithoCode
    If Not adrClone.EOF Then
        If Dir(path) <> "" Then
            Kill path
        End If
        Dim arr() As Byte
        arr = adrClone("Image")
        WriteFile path, arr
        
        SaveLithoImageToFile = True
    End If
    
    adrClone.Close
    Set adrClone = Nothing
    
End Function

Public Function GetItems() As Object
    If Not adr Is Nothing Then
        Set GetItems = adr
        Exit Function
    End If
    Set GetItems = Nothing
End Function

Private Function updateElementDescription() As Boolean

    On Error GoTo err_handler
    
    Dim adc As ADODB.Connection
    
    If Trim(sConnectionString) = "" Then Exit Function
    
    If adr Is Nothing Then Exit Function
    If adr.State <> adStateOpen Then Exit Function
    
    Set adc = New ADODB.Connection
    adc.ConnectionString = sConnectionString
    adc.CursorLocation = adUseClient
    adc.Open
    
    Dim sSql As String
    sSql = "select * from LU_Element_Dictionary "
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open sSql, adc, adOpenDynamic, adLockReadOnly
    
    Set rs.ActiveConnection = Nothing
    adc.Close
    Set adc = Nothing
    
    If rs.RecordCount > 0 Then
        
        If adr.RecordCount > 0 Then
            adr.MoveFirst
            Do While Not adr.EOF
                
                rs.Filter = "Element_Id=" & adr("Code")
                If Not rs.EOF Then
                    adr("Description") = rs("Long_Desc")
                    adr.Update
                End If
                rs.Filter = adFilterNone
                
                adr.MoveNext
            Loop
        End If
    
    End If
    
exit_function:
    rs.Close
    Set rs = Nothing
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "ElementDictionary.updateElementDescription"
    Resume exit_function
    
End Function

Private Function createDictionaryRecordset() As ADODB.Recordset
    Dim adr As New ADODB.Recordset
    adr.Fields.Append "Code", adBigInt
    adr.Fields.Append "OrderNumber", adBigInt
    adr.Fields.Append "Description", adVarChar, 100
    adr.Fields.Append "Image", adLongVarBinary, 16384   'adBSTR
    adr.Open
    
    Set createDictionaryRecordset = adr
End Function

Private Sub populateRecordsetToLID(src As ADODB.Recordset, target As LithoImageData)
'LID = LithoImageData
    target.code = src("Code")
    target.OrderNumber = src("OrderNumber")
    target.Description = src("Description")
    target.Image = src("Image")
End Sub

Private Sub Class_Initialize()
    Set adr = New ADODB.Recordset
End Sub

Private Sub Class_Terminate()
    If Not adr Is Nothing Then
        If adr.State <> adStateClosed Then
            adr.Close
        End If
        Set adr = Nothing
    End If
End Sub

Friend Function GetElementList() As ADODB.Recordset

    On Error GoTo err_handler
    
    Dim adc As ADODB.Connection
    
    Set adc = New ADODB.Connection
    adc.ConnectionString = sConnectionString
    adc.CursorLocation = adUseClient
    adc.Open
    
    Dim sSql As String
    sSql = "select Element_Id, Long_Desc from LU_Element_Dictionary order by Long_Desc"
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open sSql, adc, adOpenDynamic, adLockReadOnly
    
    Set rs.ActiveConnection = Nothing
    adc.Close
    Set adc = Nothing
    
    Set GetElementList = rs
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "ElementDictionary.GetElementList"
    Resume exit_function
    
End Function

