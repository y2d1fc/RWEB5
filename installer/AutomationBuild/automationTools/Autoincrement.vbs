Option Explicit: Dim oIPWI, arrayVersionFields, UpperBound

Set oIPWI = CreateObject("ISWiAuto16.ISWiProject")

oIPWI.OpenProject "F:\R-WEB5 Installer\R-WEB5.ism"

' read and take apart ProductVersion 
arrayVersionFields = Split(oIPWI.ProductVersion, ".", -1, 1)

' save the index of the last field 
UpperBound = UBound(arrayVersionFields)

' increment last field 
arrayVersionFields(UpperBound) = CStr(arrayVersionFields(UpperBound) + 1)

' put ProductVersion back together and write it to the project
oIPWI.ProductVersion = Join(arrayVersionFields, ".")

oIPWI.SaveProject

'MsgBox "ProductName:" & vbTab & oIPWI.ProductName & vbCrLf & _
'       "ProductVersion:" & vbTab & oIPWI.ProductVersion & vbCrLf & _
'       "ProductCode:" & vbTab & oIPWI.ProductCode


oIPWI.CloseProject 