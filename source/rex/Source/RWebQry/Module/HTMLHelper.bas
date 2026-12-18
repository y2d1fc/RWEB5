Attribute VB_Name = "HTMLHelper"
Option Explicit

Public Function SafeString(ByVal Value As String) As String

    SafeString = Replace(Value, "&", "&amp;")
    SafeString = Replace(Value, "<", "&lt;")
    SafeString = Replace(Value, ">", "&gt;")
    SafeString = Replace(Value, "'", "&apos;")
    SafeString = Replace(Value, """", "&quot;")
    
End Function
