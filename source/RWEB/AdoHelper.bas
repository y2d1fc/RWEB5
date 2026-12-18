Attribute VB_Name = "AdoHelper"
Option Explicit

#If False Then
   Dim Fields
   Dim value
#End If

Public Function GetDisconnectedRecordset(ByRef SQL As String) As ADODB.Recordset
   
    On Error GoTo ErrorHandler
   
    'Define recordset
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
   
    'Open recordset and return
    Dim blnNeedToClose As Boolean
    blnNeedToClose = False
   
   If modMain.cnRweb.State <> adStateOpen Then
      blnNeedToClose = True
      RWEB_Open
   End If
    adr.open SQL, cnRweb, adOpenStatic, adLockBatchOptimistic
    adr.ActiveConnection = Nothing
    Set GetDisconnectedRecordset = adr
   
    If blnNeedToClose Then
      modMain.RWEB_Close
    End If
   
    Exit Function
   
ErrorHandler:
   
   
End Function

Public Sub Execute(ByVal SQL As String)
   Dim blnNeedToClose As Boolean
   blnNeedToClose = False
   
   If modMain.cnRweb.State <> adStateOpen Then
      blnNeedToClose = True
      RWEB_Open
   End If

   modMain.cnRweb.Execute SQL
   
   If blnNeedToClose Then
      modMain.RWEB_Close
   End If
End Sub
Public Function GetScalar(ByRef SQL As String) As Variant
    
    'Define recordset
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    'Open recordset and return
    RWEB_Open
    adr.open SQL, cnRweb, adOpenForwardOnly, adLockReadOnly
    
    If adr.BOF And adr.EOF Then
        Exit Function
    End If
    
    GetScalar = adr(0)
    adr.Close
    Set adr = Nothing
    
End Function

'Abstract: Get index of empty columns of a Recordset
Public Function GetColumnEmptyStatus(ByRef Recordset As ADODB.Recordset) As Boolean()
   'Guard
   If Recordset Is Nothing Then
      Dim EmptyStatus() As Boolean
      GetColumnEmptyStatus = EmptyStatus
      Exit Function
   End If
   
   Dim colStatus() As Boolean
   ReDim colStatus(0 To Recordset.Fields.Count - 1)
   
   'Assume false
   Dim intCtr As Integer
   For intCtr = 0 To Recordset.Fields.Count - 1
      colStatus(intCtr) = False
   Next intCtr
   
   
   'Save bookmark
   Dim varBookmark As Variant
   varBookmark = Recordset.Bookmark
   
   Recordset.MoveFirst
   Dim intCol, ColIndex As Integer
   Dim blnFirstIteration As Boolean
   blnFirstIteration = True
   Do While Not Recordset.EOF
      For intCol = 0 To Recordset.Fields.Count - 1
         If blnFirstIteration Then
            Debug.Print "Data: '" & (Trim$(Recordset.Fields(intCol) & "")) & "'"
            colStatus(intCol) = (Trim$(Recordset.Fields(intCol) & "") = "")
         Else
            If colStatus(intCol) Then 'Only challenge the assumed empty
               If Trim$(Recordset.Fields(intCol) & "") <> "" Then
                  colStatus(intCol) = False
               End If
            End If
         End If
      Next intCol
      Recordset.MoveNext
      blnFirstIteration = False
   Loop
   
   'Restore bookmark
   Recordset.Bookmark = varBookmark
   
   Dim intIdx As Integer
   For intIdx = 0 To Recordset.Fields.Count - 1
      Debug.Print Recordset.Fields(intIdx).Name & ": " & colStatus(intIdx)
   Next intIdx
   
   'Return
   GetColumnEmptyStatus = colStatus
End Function

'YFC 20240108 Add Methode SafaDecimal (Validate if value = null)
Public Function SafeDecimal(ByVal value As Object) As Variant
   If IsNull(value) Then
     SafeDecimal = 0
     Exit Function
   End If
   
   SafeDecimal = CDec(value)
End Function


'YFC 20240108 Add Methode SafaCurrency (Validate if value = null)
Public Function SafeCurrency(ByVal value As Object) As Variant
   If IsNull(value) Then
     SafeCurrency = 0
     Exit Function
   End If
   
   SafeCurrency = CCur(value)
End Function

Public Function LithoVisibility(ByVal pValue As Variant) As Boolean
   Dim result As Boolean
   If pValue = "0" Then
      result = False
   Else
      result = True
   End If
   
   LithoVisibility = result
End Function
