VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSeriesCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"CSeries"
Attribute VB_Ext_KEY = "Member0" ,"CSeries"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' ##MODULE_SUMMARY Describes a CSeriesCol Collection object which holds a collection of CSeries objects.

Private mCol As Collection


' ##SUMMARY The Add method.
' ##RETURNS A CSeries object containing a newly created CSeries from supplied parameters.
Public Function Add(SeriesLabel As String, TrendlineLabel As String, Optional sKey As String) As CSeries
'create a new object
Dim objNewMember As CSeries
   
   Set objNewMember = New CSeries
   
   'set the properties passed into the method
   '    Set objNewMember.SeriesPoints = SeriesPoints
   objNewMember.SeriesLabel = SeriesLabel
   objNewMember.TrendlineLabel = TrendlineLabel
   
   If Len(sKey) = 0 Then
      mCol.Add objNewMember
   Else
      On Error Resume Next
      mCol.Add objNewMember, sKey
      If Err.Number <> 0 Then
         mCol.Remove sKey
         mCol.Add objNewMember, sKey
      End If
      objNewMember.Key = sKey
      On Error GoTo 0
   End If
   
   
   'return the object created
   Set Add = objNewMember
   Set objNewMember = Nothing
End Function

' ##SUMMARY The Item property.
' ##RETURNS Returns a specific CSeries member of a CSeriesCol Collection object either by position or by key.
Public Property Get Item(vntIndexKey As Variant) As CSeries
Attribute Item.VB_UserMemId = 0
On Error Resume Next
  Set Item = mCol(vntIndexKey)
  On Error GoTo 0
End Property


' ##SUMMARY The Count property.
' ##RETURNS Returns a Long (long integer) containing the number of objects in the CSeriesCol collection.
Public Property Get Count() As Long
    Count = mCol.Count
End Property


' ##SUMMARY The Remove method.
' ##RETURNS Removes a CSeries member object from the CSeriesCol Collection object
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
    'creates the collection when this class is created
    Set mCol = New Collection
End Sub


Private Sub Class_Terminate()
    'destroys collection when this class is terminated
    Set mCol = Nothing
End Sub

