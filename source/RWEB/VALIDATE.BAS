Attribute VB_Name = "modValidation"

Option Explicit
' Validation messages
Public Const VERRORMSG = "Validation Error : "
Public Const VMANDATORY = " Field is mandatory"
Public Const VNOTDOUBLE = " Field should be numeric"
Public Const VNOTLONG = " Field should contain an integer in the range +/- 2.15E9"
Public Const VNOTDATE = " Field should be a date (dd/mm/yy)"
Public Const VOUTOFRANGE = " Value outside valid range of 0 - 100 % "
Public Const VNOTTIME = " Field is not a valid Time (hh:mm:ss)"
Public Const VDUPLICATE = " Duplicate value found in recordset  "
Public Const VNOTVALIDTEXT = " Text Entry is not valid"
Public Const VNOTVALIDNUMERIC = " Field should contain a numeric value"

'YFC 20260702 == Add Validasi untuk delete run for lwd or wireline
Public Function IsValidDeleteRun(RunId As String) As Boolean
   Dim result As Boolean
   Dim sSql As String
   Dim rsTmp As ADODB.Recordset
   result = True
   
   sSql = "select Count(Pretest_Number) as JumlahRow from Wireline_Pressure_Data_Table where WRAuto = " & SqlChar(RunId)
   Set rsTmp = New ADODB.Recordset
   rsTmp.CursorLocation = adUseClient
   RWEB_Open
   rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rsTmp.ActiveConnection = Nothing
   RWEB_Close
   If Not IsNull(rsTmp.Fields("JumlahRow")) Then
       If rsTmp.Fields("JumlahRow") > 0 Then
           result = False
       End If
   End If
   
   IsValidDeleteRun = result
End Function

Public Function IsValidDouble(sNumber) As Boolean
On Error Resume Next
    Dim dbl As Double
    
    IsValidDouble = True
    
    ' Null length strings count as Doubles (!)
    If (Len(sNumber) > 0) Then
        On Error GoTo NotValidDouble
        dbl = CDbl(sNumber)
        On Error GoTo 0
        Exit Function
    
NotValidDouble:
        On Error GoTo 0
        IsValidDouble = False
    End If
    
End Function
Public Function IsValidMandatory(sField As String) As Boolean
On Error Resume Next
    Dim i As Integer
    Dim bNonWhite As Boolean

    IsValidMandatory = True
    If Len(sField) = 0 Then
        IsValidMandatory = False
    Else
        ' Check if the field is all whitespace
        bNonWhite = False
        For i = 1 To Len(sField)
            If Mid$(sField, i, 1) <> " " Then
                bNonWhite = True
            End If
        Next i
        IsValidMandatory = bNonWhite
    End If
    
End Function
Public Function IsValidLong(sNumber As String) As Boolean
    Dim L As Long
    IsValidLong = True
   ' Null length strings count as Longs (!)
    If (Len(sNumber) > 0) Then
        On Error GoTo NotValidLong
        L = CLng(sNumber)
        On Error GoTo 0
        Exit Function
    
NotValidLong:
        On Error GoTo 0
        IsValidLong = False
        Resume Next
    End If
    
End Function
Public Function IsValidDate(sDate As String) As Boolean
On Error Resume Next
    If IsNull(sDate) Then
        IsValidDate = False
    Else
        IsValidDate = IsDate(sDate)
    End If
End Function
Public Function IsWhiteSpace(sS As String) As Boolean
On Error Resume Next
    IsWhiteSpace = False
    If ((sS = " ") Or (sS = Chr$(10)) Or (sS = Chr$(13))) Then
        IsWhiteSpace = True
    End If
    
End Function
Public Function MakeNice(s As String) As String
On Error Resume Next
    ' Returns a 'nice' string with nasty characters removed
       
    Dim i As Integer
    Dim c As String
    
    MakeNice = ""
    For i = 1 To Len(s)
        c = Asc(Mid$(s, i, 1))
        If ((c >= Asc("a") And c <= Asc("z")) Or _
             (c >= Asc("A") And c <= Asc("Z")) Or _
             (c >= Asc("0") And c <= Asc("9")) Or _
             (c = Asc("."))) Then
            MakeNice = MakeNice & Chr$(c)
        End If
    Next i
    
End Function
Public Function MakeNumber(s As String) As String
    
    ' Returns a 'number' string with nasty characters removed
On Error Resume Next
    Dim i As Integer
    Dim c As String
    
    MakeNumber = ""
    For i = 1 To Len(s)
        c = Asc(Mid$(s, i, 1))
        If ((c >= Asc("0") And c <= Asc("9")) Or _
             (c = Asc("."))) Then
            MakeNumber = MakeNumber & Chr$(c)
        End If
    Next i
       
End Function
Public Sub MoveToTextBox(tb As Control)
On Error Resume Next
    ' Moves to a text box and selects it
    On Error Resume Next
    tb.SetFocus
    tb.SelStart = 0
    tb.SelLength = Len(tb.Text)
    On Error GoTo 0
End Sub
Public Sub GotoTextBox(tb As Control)
On Error Resume Next
    ' Moves to a text box and doesn't select it
    tb.SetFocus
    
End Sub
Public Function RemoveCRLF(s As String) As String
    Dim i As Integer
    Dim c As String
On Error Resume Next
    ' Removes CR/LF from a string, and replaces double quotes with single quotes
    RemoveCRLF = ""
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If ((c = Chr$(13)) Or (c = Chr$(10)) _
        Or (c = Chr$(34)) Or (c = Chr$(39))) Then
            c = " "
        End If
        RemoveCRLF = RemoveCRLF & c
    Next i
End Function
Public Function S2L(s As String) As Long
On Error Resume Next
    ' Converts a string to a long, with checking
    On Error GoTo Invalid
        S2L = CLng(s)
    On Error Resume Next
    Exit Function
Invalid:
    On Error Resume Next
    S2L = 0
End Function
Public Function S2D(s As String) As Double
On Error Resume Next
    ' Converts a string to a double, with checking
    On Error GoTo Invalid
        S2D = CDbl(s)
    On Error Resume Next
    Exit Function
    
Invalid:
    On Error Resume Next
    S2D = 0#
End Function

Public Function Field2Text(Field As Variant) As String
On Error Resume Next
    If IsNull(Field) Then
        Field2Text = ""
    Else
        Field2Text = CStr(Field)
    End If
    
End Function
Public Function TruncateField(cControl As Control, iLength As Variant)
On Error Resume Next
    Dim iCursor As Integer
    Dim iSelStart As Integer, iSelLength
    Static bTruncInAction As Boolean
    If iLength > 0 Then
        iLength = iLength - 1
    End If
    If Not (bTruncInAction) Then
        bTruncInAction = True
        If (iLength <> -1) And (Len(cControl.Text) >= iLength) Then
            iCursor = cControl.SelStart
            cControl.Text = VBA.Left$(cControl.Text, iLength) 'VBA.Left$(cControl.Text, iLength)
            cControl.SelStart = iCursor
            Beep
        End If

    End If
    bTruncInAction = False
  
End Function

