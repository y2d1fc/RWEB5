VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEncoding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'================================================================================
'GetEncodingOptions
'Desc: This subroutine will populate the encoding list for the drop down combo
'box. The default selection will be "ISO-8859-1" as it is single character and
'handles most of the European characters as well. Each entry should not contain
'spaces within the encoding type itself, as this would not be valid and will
'also serve to split the string later when extracting the encoding type without
'the description.
'
'The list of options comes from W3C themselves, in their drop-down combo box.
'http://qa-dev.w3.org/wmvs/HEAD/check?uri=http://www.microsoft.com/
'
'Created by: Rob Francis
'Creation date: 2 May 2006
'================================================================================
Public Sub GetEncodingOptions(ByRef cboEncoding As ComboBox)
    With cboEncoding
        .AddItem "utf-8 (Unicode, worldwide)"
        .AddItem "utf-16 (Unicode, worldwide)"
        .AddItem "iso-8859-1 (Western Europe)"
        .AddItem "iso-8859-2 (Central Europe)"
        .AddItem "iso-8859-3 (Southern Europe)"
        .AddItem "iso-8859-4 (North European)"
        .AddItem "iso-8859-5 (Cyrillic)"
        .AddItem "iso-8859-6-i (Arabic)"
        .AddItem "iso-8859-7 (Greek)"
        .AddItem "iso-8859-8 (Hebrew, visual)"
        .AddItem "iso-8859-8-i (Hebrew, logical)"
        .AddItem "iso-8859-9 (Turkish)"
        .AddItem "iso-8859-10 (Latin 6)"
        .AddItem "iso-8859-13 (Latin 7, Baltic Rim)"
        .AddItem "iso-8859-14 (Latin 8, Celtic)"
        .AddItem "iso-8859-15 (Latin 9)"
        .AddItem "iso-8859-16 (Latin 10)"
        .AddItem "us-ascii (basic English)"
        .AddItem "euc-jp (Japanese, Unix)"
        .AddItem "shift_jis (Japanese, Win/Mac)"
        .AddItem "iso-2022-jp (Japanese, email)"
        .AddItem "euc-kr (Korean)"
        .AddItem "gb2312 (Chinese, simplified)"
        .AddItem "gb18030 (Chinese, simplified)"
        .AddItem "big5 (Chinese, traditional)"
        .AddItem "tis-620 (Thai)"
        .AddItem "koi8-r (Russian)"
        .AddItem "koi8-u (Ukrainian)"
        .AddItem "iso-ir-111 (Cyrillic KOI-8)"
        .AddItem "macintosh (MacRoman)"
        .AddItem "windows-1250 (Central Europe)"
        .AddItem "windows-1251 (Cyrillic)"
        .AddItem "windows-1252 (Western Europe)"
        .AddItem "windows-1253 (Greek)"
        .AddItem "windows-1254 (Turkish)"
        .AddItem "windows-1255 (Hebrew)"
        .AddItem "windows-1256 (Arabic)"
        .AddItem "windows-1257 (Baltic Rim)"
        .AddItem "None"
        .Text = "iso-8859-1 (Western Europe)"
    End With
End Sub



'================================================================================
'GetXMLEncodingType
'Desc: This function extracts the encoding type from the currently selected
'encoding type (combobox).
'Created by: Rob Francis
'Creation date: 2 May 2006
'================================================================================
Public Function GetXMLEncodingType(ByRef cboEncoding As ComboBox) As String
Dim strXML() As String
Dim strResult As String
    'Separate the encoding type from the description (based on space character)
    strXML = Split(cboEncoding.Text)
    
    'Get the encoding type
    If strXML(0) = "None" Then
        strResult = ""
    Else
        'eg.   encoding="iso-8859-1"
        strResult = " encoding=""" & strXML(0) & """"
    End If
    
    'Return the encoding type
    GetXMLEncodingType = strResult
End Function

