VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLineCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"CLine"
Attribute VB_Ext_KEY = "Member0" ,"CLine"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' ##MODULE_SUMMARY Describes a CLineCol Collection object which holds a collection of CLine objects.

Private mCol As Collection

' ##SUMMARY The Add method.
' ##RETURNS A CLine object containing a newly created CLine from supplied parameters.
Public Function Add(Caption As String, Color As Long, ByVal PtA As CSeriesPoint, ByVal PtB As CSeriesPoint, Optional sKey As String) As CLine
    'create a new object
    Dim objNewMember As CLine
    Set objNewMember = New CLine


    'set the properties passed into the method
    objNewMember.Caption = Caption
    objNewMember.Color = Color
    If IsObject(PtA) Then
        'Set objNewMember.PtA = PtA
        objNewMember.PtA.X = PtA.X
        objNewMember.PtA.Y = PtA.Y
        
'    Else
'        objNewMember.PtA = PtA
    End If
    
    If IsObject(PtB) Then
        'Set objNewMember.PtB = PtB
        objNewMember.PtB.X = PtB.X
        objNewMember.PtB.Y = PtB.Y
'    Else
'        objNewMember.PtB = PtB
    End If
    If Len(sKey) = 0 Then
        mCol.Add objNewMember
    Else
        mCol.Add objNewMember, sKey
    End If


    'return the object created
    Set Add = objNewMember
    Set objNewMember = Nothing


End Function


' ##SUMMARY The Item property.
' ##RETURNS Returns a specific CLine member of a CLineCol Collection object either by position or by key.
Public Property Get Item(vntIndexKey As Variant) As CLine
Attribute Item.VB_UserMemId = 0
On Error Resume Next
  Set Item = mCol(vntIndexKey)
  On Error GoTo 0
End Property


' ##SUMMARY The Count property.
' ##RETURNS Returns a Long (long integer) containing the number of objects in the CLineCol collection.
Public Property Get Count() As Long
    Count = mCol.Count
End Property


' ##SUMMARY The Remove method.
' ##RETURNS Removes a CLine member object from the CLineCol Collection object
Public Sub Remove(vntIndexKey As Variant)
    mCol.Remove vntIndexKey
End Sub


' ##SUMMARY The NewEnum property.
' ##RETURNS Allows you to enumerate the collection with the For...Each syntax
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = mCol.[_NewEnum]
End Property


Private Sub Class_Initialize()
    Set mCol = New Collection
End Sub


Private Sub Class_Terminate()
    Set mCol = Nothing
End Sub

