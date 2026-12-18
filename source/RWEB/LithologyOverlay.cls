VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LithologyOverlay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Public Function GetOverlayData(pConn As ADODB.Connection, pHoleId As String, pUserId As String) As ADODB.Recordset
Dim adrMain As ADODB.Recordset
Dim sSql As String

   'get overlay data
   sSql = "SELECT A.COAuto, A.HoleId, A.UserId, A.TopDepth, A.BottomDepth, A.Lithology, A.Visible" _
         & " FROM Interpretive_Lithology_Table A" _
         & " WHERE A.HoleId = " & SqlChar(pHoleId) _
         & " ORDER BY A.TopDepth"
   
   '& " AND A.UserId = " & SqlChar(pUserId) _

   Set adrMain = Nothing
   Set adrMain = New ADODB.Recordset
   adrMain.CursorLocation = adUseClient
   
   adrMain.open sSql, cnRweb, adOpenKeyset, adLockBatchOptimistic, adCmdText
   Set adrMain.ActiveConnection = Nothing

   Set GetOverlayData = adrMain

End Function
