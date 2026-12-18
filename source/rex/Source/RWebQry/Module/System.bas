Attribute VB_Name = "System"

'Module         : System
'Abstract       : Routines to retrieve system information
'Author         : Dany Irawan
'Created        : August 20, 2005
'Dependency     : -
'Modifications  :

Option Explicit

Private mvarLocaleID As Long

Public Property Get LocaleID() As Long
    
    On Error GoTo ErrorHandler
    
    If mvarLocaleID = 0 Then
        mvarLocaleID = GetUserDefaultLCID()
    End If
    
    LocaleID = mvarLocaleID
    
    Exit Sub
    
ErrorHandler:
    
    LocaleID = 0
    
End Property

Private Function LocaleInfo(ByVal locale As Long, ByVal LocaleType As Long) As String
    
    Dim length As Long
    Dim buf As String * 1024

    length = GetLocaleInfo(locale, LocaleType, buf, Len(buf))
    LocaleInfo = Left$(buf, length - 1)
    
End Function

Public Function GetShortDateFormat() As String
    
    On Error GoTo ErrorHandler
    
    GetShortDateFormat = LocaleInfo(LocaleID, LOCALE_SSHORTDATE)
    
    Exit Function
    
ErrorHandler:
    
    GetShortDateFormat = ""
    
End Function

Public Function GetDecimalSeparator() As String

    GetDecimalSeparator = LocaleInfo(LocaleID, LOCALE_SDECIMAL)
    
End Function

Public Function GetThousandSeparator() As String
    
    GetThousandSeparator = LocaleInfo(LocaleID, LOCALE_STHOUSAND)
    
End Function

Public Function GetNumericFormat() As String
    
    GetNumericFormat = "###,###." & String(GetDecimalDigits() - 1, "#") & "0"
    
End Function

Public Function GetDecimalSymbol() As String
    
    If CStr(1.5) = "1.5" Then
        GetDecimalSymbol = "."
    Else
        GetDecimalSymbol = ","
    End If
    
End Function

Public Function GetDecimalDigits() As Integer
    
    GetDecimalDigits = LocaleInfo(LocaleID, LOCALE_IDIGITS)
    
End Function
