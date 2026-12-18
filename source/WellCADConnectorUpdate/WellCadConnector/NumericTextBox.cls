VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "NumericTextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public Enum ValidationEnum
    ValidateInteger = 0
    ValidateDecimal = 1
End Enum
Private strSavedText As String
Private strDecimalSymbol As String * 1
Private strThousandSeparator As String * 1

'member variables
Private WithEvents mtxtTextBox As TextBox
Attribute mtxtTextBox.VB_VarHelpID = -1

Private mintValidationType As ValidationEnum    'default=0
Private mlngMaxValue As Long

Private Function fctGetDecimalSymbol() As String
'credit to Gianfranco Callino
    fctGetDecimalSymbol = Mid$(CStr(1.1), 2, 1)
End Function

Private Function fctIsDecimal(ByRef pstrText As String) As Boolean
    fctIsDecimal = False
    
    If Not (pstrText Like "*[!0-9" & strDecimalSymbol & "-]*") Then
        If Not (pstrText Like "?*[-]*") Then
            If Not (pstrText Like "[" & strDecimalSymbol & "-]") Then
                If Not (pstrText Like "*" & strDecimalSymbol & "*" & strDecimalSymbol & "*") Then
                    fctIsDecimal = True
                End If
            End If
        End If
    End If
            
End Function

Private Sub subValidateInteger()
Dim strText As String
Dim lngCaretPos As Long
    
    'save caret position
    lngCaretPos = mtxtTextBox.SelStart
    
   'validate
    strText = Trim$(mtxtTextBox.Text)
    If Not strText Like String(Len(strText), "#") Then
        mtxtTextBox.Text = strSavedText
        mtxtTextBox.SelStart = lngCaretPos
    Else
        If mlngMaxValue <> 0 And Len(strText) <> 0 Then
            If CLng(strText) > mlngMaxValue Then
                mtxtTextBox.Text = strSavedText
                mtxtTextBox.SelStart = lngCaretPos
            Else
                strSavedText = strText
            End If
        Else
            strSavedText = strText
        End If
    End If
End Sub

Private Sub subValidateDecimal()
Dim strText As String
Dim lngCaretPos As Long
Dim curAmount As Currency

On Error GoTo errhandler
    'save caret position
    lngCaretPos = mtxtTextBox.SelStart
    
   'validate
    strText = Trim$(mtxtTextBox.Text)
    If Not fctIsDecimal(strText) Then
        mtxtTextBox.Text = strSavedText
        mtxtTextBox.SelStart = lngCaretPos
    Else
        
        If mlngMaxValue <> 0 And Len(strText) <> 0 Then
            If CLng(strText) > mlngMaxValue Then
                mtxtTextBox.Text = strSavedText
                mtxtTextBox.SelStart = lngCaretPos
            Else
                strSavedText = strText
            End If
        Else
            strSavedText = strText
        End If
    End If
    Exit Sub
errhandler:
MsgBox Err.Description
    strSavedText = ""
End Sub

Public Sub Init(ByRef ptxtObject As Object, Optional ByVal pintValue As ValidationEnum = ValidateInteger, _
    Optional plngMaxValue As Long = 0)
    Set mtxtTextBox = ptxtObject
    mtxtTextBox.Text = strSavedText
    mintValidationType = pintValue
    mlngMaxValue = plngMaxValue
End Sub

Private Sub Class_Initialize()
    strSavedText = ""
    strDecimalSymbol = fctGetDecimalSymbol
    strThousandSeparator = IIf(strDecimalSymbol = ".", ",", ".")
    mintValidationType = ValidateInteger
    mlngMaxValue = 0
End Sub

Private Sub Class_Terminate()
    Set mtxtTextBox = Nothing
End Sub

Private Sub mtxtTextBox_Change()
Static blnIsActive As Boolean
    
    'prevent recursion
    If blnIsActive Then Exit Sub
    blnIsActive = True
        
    'validate
    'If IsNumeric(mtxtTextBox.Text) Then
        If mintValidationType = ValidateInteger Then
            subValidateInteger
        ElseIf mintValidationType = ValidateDecimal Then
            subValidateDecimal
        End If
    ''Else
    '    mtxtTextBox.Text = ""
    'End If
    
    'ready for other changes
    blnIsActive = False
    
End Sub

Private Sub mtxtTextBox_GotFocus()
'On Error GoTo ErrorHandler
'    If mtxtTextBox.Locked Then Exit Sub
'    If Not mtxtTextBox.Enabled Then Exit Sub
'    If mintValidationType = ValidateInteger Then Exit Sub
'
'    Dim curTemp As Currency
'    If Trim$(mtxtTextBox.Text) <> "" Then
'        curTemp = CCur(mtxtTextBox.Text)
'        mtxtTextBox.Text = CStr(curTemp)
'    End If
'    Exit Sub
'ErrorHandler:
    

End Sub

Private Sub mtxtTextBox_LostFocus()
'On Error GoTo ErrorHandler
'    If mtxtTextBox.Locked Then Exit Sub
'    If Not mtxtTextBox.Enabled Then Exit Sub
'    If mintValidationType = ValidateInteger Then Exit Sub
    
'    Dim curTemp As Currency
'    If Trim$(mtxtTextBox.Text) <> "" Then
'        curTemp = CCur(mtxtTextBox.Text)
'        mtxtTextBox.Text = Format(curTemp, strCurFormat)
'    End If
    Exit Sub
ErrorHandler:
    
End Sub

