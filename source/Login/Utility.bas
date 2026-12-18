Attribute VB_Name = "Utility"

Option Explicit

Private Const BLOCK_SIZE = 16384
Private adrWell As ADODB.Recordset
'

Public Function GetAggregateReadAccess(ByRef Permissions As Collection) As AggregateAccessStatus
    
    If Permissions.Count = 0 Then
        GetAggregateReadAccess = None
        Exit Function
    End If
    
    Dim objModuleAccessCol As clsModuleAccessCol, i As Long
    For Each objModuleAccessCol In Permissions
        If objModuleAccessCol.GetAggregateReadAccess = All Then
            i = i + 1
        ElseIf objModuleAccessCol.GetAggregateReadAccess = Mixed Then
            GetAggregateReadAccess = Mixed
            Exit Function
        End If
    Next objModuleAccessCol
    
    GetAggregateReadAccess = Utility.GetAggregateStatus(Permissions.Count, i) ' IIf(i = mobjWellModuleAccess.Count, All, Mixed)
    
End Function

Public Sub SetAggregateReadAccess(ByRef Permissions As Collection, ByVal HasAccess As Boolean)

    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In Permissions
        objModuleAccessCol.SetAggregateReadAccess HasAccess
    Next objModuleAccessCol
    
End Sub

Public Sub SetAggregateWriteAccess(ByRef Permissions As Collection, ByVal HasAccess As Boolean)

    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In Permissions
        objModuleAccessCol.SetAggregateWriteAccess HasAccess
    Next objModuleAccessCol
    
End Sub

Public Function GetAggregateModuleReadAccess(ByRef Permissions As Collection, ByRef Module As clsModule) As AggregateAccessStatus
    
    Dim objModuleAccessCol As clsModuleAccessCol, i As Long
    For Each objModuleAccessCol In Permissions
        If objModuleAccessCol.GetModuleReadAccess(Module) Then
            i = i + 1
        End If
    Next objModuleAccessCol
    
    GetAggregateModuleReadAccess = Utility.GetAggregateStatus(Permissions.Count, i)
    
End Function

Public Function GetAggregateModuleWriteAccess(ByRef Permissions As Collection, ByRef Module As clsModule) As AggregateAccessStatus
    
    Dim objModuleAccessCol As clsModuleAccessCol, i As Long
    For Each objModuleAccessCol In Permissions
        If objModuleAccessCol.GetModuleWriteAccess(Module) Then
            i = i + 1
        End If
    Next objModuleAccessCol
    
    GetAggregateModuleWriteAccess = Utility.GetAggregateStatus(Permissions.Count, i)
    
End Function

Public Function GetAggregateWriteAccess(ByRef Permissions As Collection) As AggregateAccessStatus
    
    If Permissions.Count = 0 Then
        GetAggregateWriteAccess = None
        Exit Function
    End If
    
    Dim objModuleAccessCol As clsModuleAccessCol, i As Long
    For Each objModuleAccessCol In Permissions
        If objModuleAccessCol.GetAggregateWriteAccess = All Then
            i = i + 1
        ElseIf objModuleAccessCol.GetAggregateWriteAccess = Mixed Then
            GetAggregateWriteAccess = Mixed
            Exit Function
        End If
    Next objModuleAccessCol
    
    GetAggregateWriteAccess = Utility.GetAggregateStatus(Permissions.Count, i) ' IIf(i = permissions.Count, All, None)
    
End Function

'Abstract   : Set this user's read access for certain module and all selected wells.
Public Sub SetAggregateModuleReadAccess(ByRef Permissions As Collection, ByRef Module As clsModule, ByVal Access As Boolean)
    
    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In Permissions
        objModuleAccessCol.SetModuleReadAccess Module, Access
    Next objModuleAccessCol
    
End Sub

'Abstract   : Set this user's write access for certain module and all selected wells.
Public Sub SetAggregateModuleWriteAccess(ByRef Permissions As Collection, ByRef Module As clsModule, ByVal Access As Boolean)
    
    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In Permissions
        objModuleAccessCol.SetModuleWriteAccess Module, Access
    Next objModuleAccessCol
    
End Sub

Public Function GetAggregateStatus(ByVal Max As Long, ByVal Count As Long) As AggregateAccessStatus
    
    If Max = 0 Then
        GetAggregateStatus = None
        Exit Function
    End If
    
    If Count = Max Then
        GetAggregateStatus = All
    ElseIf Count > 0 Then
        GetAggregateStatus = Mixed
    ElseIf Count = 0 Then
        GetAggregateStatus = None
    End If
    
End Function

Public Sub BlobToFile(fld As ADODB.Field, fName As String, Optional FieldSize As Long = -1, Optional Threshold As Long = 1048576)
'
' Assumes file does not exist
' Data cannot exceed approx. 2Gb in size
'
Dim F As Long, bData() As Byte, sData As String
    
    If fName = "" Then
       '// fName = CreateTempFile("STN")
    End If
    
    F = FreeFile
    Open fName For Binary As #F
    Select Case fld.Type
        Case adLongVarBinary
            If FieldSize = -1 Then   ' blob field is of unknown size
                WriteFromUnsizedBinary F, fld
            Else                     ' blob field is of known size
                If FieldSize > Threshold Then   ' very large actual data
                    WriteFromBinary F, fld, FieldSize
                Else                            ' smallish actual data
                    bData = fld.Value
                    Put #F, , bData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
        
        Case adLongVarChar, adLongVarWChar
            If FieldSize = -1 Then
                WriteFromUnsizedText F, fld
            Else
                If FieldSize > Threshold Then
                    WriteFromText F, fld, FieldSize
                Else
                    sData = fld.Value
                    Put #F, , sData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
    End Select
    Close #F
End Sub

Private Sub WriteFromBinary(ByVal F As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data() As Byte, BytesRead As Long
    Do While FieldSize <> BytesRead
        If FieldSize - BytesRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            BytesRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            BytesRead = BytesRead + BLOCK_SIZE
        End If
        Put #F, , Data
    Loop
End Sub

Private Sub WriteFromUnsizedBinary(ByVal F As Long, fld As ADODB.Field)
Dim Data() As Byte, temp As Variant
  
    Do
        temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(temp) Then Exit Do
        Data = temp
        Put #F, , Data
    Loop While LenB(temp) = BLOCK_SIZE
End Sub

Private Sub WriteFromText(ByVal F As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data As String, CharsRead As Long
  
    Do While FieldSize <> CharsRead
        If FieldSize - CharsRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            CharsRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            CharsRead = CharsRead + BLOCK_SIZE
        End If
        Put #F, , Data
    Loop
End Sub

Private Sub WriteFromUnsizedText(ByVal F As Long, fld As ADODB.Field)
Dim Data As String, temp As Variant

    Do
        temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(temp) Then Exit Do
        Data = temp
        Put #F, , Data
    Loop While Len(temp) = BLOCK_SIZE
End Sub

Public Sub SetPictureBoxImage(ByRef PictureBox As PictureBox, ByRef ImagePath As String)
    Set PictureBox.Picture = LoadPicture(ImagePath)
End Sub

'This should be in clsWellData but can't have static members in VB class for caching :(
Public Function GetWellName(ByVal WellId As String) As String
   
    If adrWell Is Nothing Then
        Set adrWell = New ADODB.Recordset
        adrWell.CursorLocation = adUseClient
        adrWell.Open "Select Seq, Well from Well_Table", Database.Connection, adOpenStatic, adLockReadOnly
        adrWell.ActiveConnection = Nothing
    End If
   
    If Trim$(WellId) = "" Then
        Exit Function
    End If
    
    adrWell.Filter = "Seq = '" & WellId & "'"
    If adrWell.RecordCount > 0 Then
        GetWellName = Trim$(adrWell.Fields("Well") & "")
    End If
   
End Function
