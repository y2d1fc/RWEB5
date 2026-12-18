VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "HandyConversion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mConnectionString As String
Private mErrorNumber As Long
Private mErrorMsg As String

Public Property Get ConnectionString() As String
  ConnectionString = mConnectionString
End Property
Public Property Let ConnectionString(ByVal vNewValue As String)
  mConnectionString = vNewValue
End Property
Public Property Get ErrorMsg() As String
  ErrorMsg = mErrorMsg
End Property
Public Property Get ErrorNumber() As Long
  ErrorNumber = mErrorNumber
End Property

Public Sub HandyConversion()
   
  Dim cnn As ADODB.Connection
  Dim rs_shape As ADODB.Recordset
  Dim rs_unit As ADODB.Recordset
  
  Dim sqlShape As String
  Dim sqlCat As String
  Dim sqlUnit As String
    
  On Error GoTo err_handler
    
' check something is in connection string
  If Len(mConnectionString) = 0 Then
    mErrorNumber = 110
    mErrorMsg = "Empty connection string."
    Exit Sub
  End If
  
  Set cnn = New ADODB.Connection
  cnn.ConnectionString = mConnectionString
  cnn.Open
     
  Set rs_unit = New ADODB.Recordset
  
     
  sqlCat = "{SELECT LU_Unit_Categories.Unit_Cat_Id, " _
    & "LU_Unit_Categories.Unit_Cat_Name " _
    & "FROM LU_Unit_Categories ORDER BY Unit_Cat_Name} "
     
  sqlUnit = "{SELECT LU_Units.LU_Id, " _
     & "LU_Units.Unit_Id, " _
     & "LU_Units.Unit_Cat_Id, " _
     & "LU_Units.Unit_Name, " _
     & "LU_Units.Unit_LongName, " _
     & "LU_Units.SI_Flag " _
     & "From LU_Units} "
     
   sqlShape = "SHAPE " & sqlCat & "AS Categories " _
    & "APPEND (" & sqlUnit & "AS Units " _
    & "RELATE Unit_Cat_Id to Unit_Cat_Id) AS Units "
    
   Set rs_shape = New ADODB.Recordset
   rs_shape.CursorLocation = adUseClient
   rs_shape.Open sqlShape, cnn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_shape.ActiveConnection = Nothing
   
   
   If rs_shape.RecordCount = 0 Then
     mErrorNumber = 120
     mErrorMsg = "Reference tables LU_Units or LU_Unit_Categories have no data."
     Exit Sub
   End If
       
   cnn.Close
   
   rs_shape.Filter = "[Unit_Cat_Id] > 0"
       
  

  Load frmTestConversion
  
  With frmTestConversion
    Set .cnn = cnn
    Set .rs_shape = rs_shape
    Set .rs_unit = rs_unit
    .cur_cat_id = Null
    .Initialise
    If .lErrorNumber <> 0 Then
      mErrorNumber = .lErrorNumber
      mErrorMsg = .ErrorMsg
      Unload frmTestConversion
      Exit Sub
    Else
      .Show vbModal
    End If
  End With
  
exit_sub:
  Exit Sub
  
err_handler:
  mErrorNumber = Err.Number
  mErrorMsg = Err.Description
  Resume exit_sub
  
End Sub

Private Sub Class_Initialize()
  mConnectionString = ""
  mErrorNumber = 0
  mErrorMsg = ""
End Sub
