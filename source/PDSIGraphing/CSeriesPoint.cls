VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSeriesPoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' ##MODULE_SUMMARY Describes the CSeriesPoint

Private mvarX As Double
Private mvarY As Double
Private mvarKey As Variant
Private mvarIsNew As Boolean
Private mvarDeleted As Boolean
Private mvarRecID As String


' ##SUMMARY The Key property
' ##RETURNS A unique string expression that specifies a key string that can be used, instead of a positional index, to access a member of the collection
Public Property Get Key() As Variant
    If IsObject(mvarKey) Then
        Set Key = mvarKey
    Else
        Key = mvarKey
    End If
End Property
Public Property Let Key(ByVal vData As Variant)
    mvarKey = vData
End Property
Public Property Set Key(ByVal vData As Variant)
    Set mvarKey = vData
End Property


' ##SUMMARY The Y property
' ##RETURNS A Double indicating the Y coordinate position of the CSeriesPoint object
Public Property Get Y() As Double
    Y = mvarY
End Property
Public Property Let Y(ByVal vData As Double)
    mvarY = vData
End Property


' ##SUMMARY The X property
' ##RETURNS A Double indicating the X coordinate position of the CSeriesPoint object
Public Property Get X() As Double
    X = mvarX
End Property
Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property


' ##SUMMARY The IsNew property
' ##RETURNS A Boolean indicating whether the CSeriesPoint object is new to its corresponding series for database persistence
Public Property Get IsNew() As Boolean
    IsNew = mvarIsNew
End Property
Public Property Let IsNew(ByVal vData As Boolean)
    mvarIsNew = vData
End Property


' ##SUMMARY The Deleted property
' ##RETURNS A Boolean indicating whether the CSeriesPoint object is to be removed from its corresponding series for database persistence
Public Property Get Deleted() As Boolean
    Deleted = mvarDeleted
End Property
Public Property Let Deleted(ByVal vData As Boolean)
    mvarDeleted = vData
End Property


' ##SUMMARY The RecID property
' ##RETURNS A String {guid} indicating the source data element of the CSeriesPoint
' ##REMARKS This typically refers to Wireline_Pressure_Data_Table.WPDAuto
Public Property Get RecID() As String
    RecID = mvarRecID
End Property
Public Property Let RecID(ByVal vData As String)
    mvarRecID = vData
End Property


Private Sub Class_Initialize()
   mvarX = 0
   mvarY = 0
   mvarIsNew = True
   mvarDeleted = False
   mvarRecID = ""
End Sub
