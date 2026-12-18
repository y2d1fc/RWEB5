Attribute VB_Name = "Regional"
Option Explicit

'#### REGIONAL SETTING FUNCTIONS ####

Global DECIMAL_SEPARATOR As String
Global THOUSAND_SEPARATOR As String

Global FORMAT_0_DECIMAL As String
Global FORMAT_1_DECIMAL As String
Global FORMAT_2_DECIMAL As String
Global FORMAT_3_DECIMAL As String
Global FORMAT_4_DECIMAL As String
Global FORMAT_5_DECIMAL As String
Global FORMAT_6_DECIMAL As String
Global FORMAT_7_DECIMAL As String

Private isInitialized As Boolean

Public Sub InitializeRegionalSetting()
   isInitialized = True

   DECIMAL_SEPARATOR = GetDecimalSeparator()
   THOUSAND_SEPARATOR = GetThousandSeparator()
   
   FORMAT_0_DECIMAL = GetNumberFormat("0")
   FORMAT_1_DECIMAL = GetNumberFormat("0", "0")
   FORMAT_2_DECIMAL = GetNumberFormat("0", "00")
   FORMAT_3_DECIMAL = GetNumberFormat("0", "000")
   FORMAT_4_DECIMAL = GetNumberFormat("0", "0000")
   FORMAT_5_DECIMAL = GetNumberFormat("0", "00000")
   FORMAT_6_DECIMAL = GetNumberFormat("0", "000000")
   FORMAT_7_DECIMAL = GetNumberFormat("0", "000000")
   
End Sub

Public Function FormatEx(vExpression As Variant, Optional vFormat As Variant)
   If IsNumeric(vExpression) Then
      Dim decimalCount As Long
      Dim decimalSeparatorPosition As Integer
      decimalCount = 0
      decimalSeparatorPosition = InStr(1, CStr(vFormat), ".")
      If decimalSeparatorPosition > 0 Then
         decimalCount = Len(CStr(vFormat)) - decimalSeparatorPosition
      End If
      FormatEx = FormatNumber(vExpression, decimalCount)
   Else
      FormatEx = Format(vExpression, vFormat)
   End If
End Function

Public Function GetNumberFormat(sInteger As String, Optional sDecimal As String = "") As String
   Dim result As String
   
   If Not isInitialized Then
      InitializeRegionalSetting
   End If
   
   If InStr(1, sInteger, DECIMAL_SEPARATOR) > 0 Then
      result = Replace(sInteger, DECIMAL_SEPARATOR, THOUSAND_SEPARATOR)
   Else
      result = sInteger
   End If
   
   If Trim(sDecimal) <> "" Then
      result = result & DECIMAL_SEPARATOR & sDecimal
   End If
   
   GetNumberFormat = result
   
End Function



Private Function GetDecimalSeparator() As String
   GetDecimalSeparator = Mid(Format(1.234), 2, 1)
End Function

Private Function GetThousandSeparator() As String
   Dim strDecimal As String
   strDecimal = GetDecimalSeparator()
   
   If strDecimal = "." Then
      GetThousandSeparator = ","
   Else
      GetThousandSeparator = "."
   End If
End Function

