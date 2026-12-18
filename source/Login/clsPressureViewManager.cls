VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPressureViewManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const ERROR_BASE As Long = 70000
Private Const ERROR_SOURCE As String = "PressureViewManager"

Private Const SQL_SELECT_PRESSURE_VIEW_ID_BY_USER_ID As String = "Select PVAuto From WLPView Where UserID = ?"
Private Const SQL_SELECT_GRADIENT_ID_BY_PRESSURE_VIEW_ID As String = "Select PVGAuto From WLPView_Gradient Where PVAuto = ?"
Private Const SQL_SELECT_PLOT_ID_BY_PRESSURE_VIEW_ID As String = "Select PVPAuto From WLPView_Plot Where PVAuto = ?"
Private Const SQL_SELECT_PRESSURE_VIEW_COUNT_BY_USER_ID As String = "Select Count(*) From WLPView Where UserID = ?"

Private Const SQL_DELETE_PRESSURE_VIEW_BY_ID As String = "Delete From WLPView Where PVAuto = ?"
Private Const SQL_DELETE_FONT_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_Fonts Where PVAuto = ?"
Private Const SQL_DELETE_TEXT_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_Text Where PVAuto = ?"
Private Const SQL_DELETE_LINE_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_Line Where PVAuto = ?"
Private Const SQL_DELETE_DATA_RUN_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_DataRun Where PVAUto = ?"
Private Const SQL_DELETE_PLOT_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_Plot Where PVAuto = ?"
Private Const SQL_DELETE_GRADIENT_BY_PRESSURE_VIEW_ID As String = "Delete From WLPView_Gradient Where PVAuto = ?"
Private Const SQL_DELETE_PLOT_AXIS_BY_PLOT_ID As String = "Delete From WLPView_PlotAxis Where PVPAuto = ?"
Private Const SQL_DELETE_PLOT_SERIES_BY_PLOT_ID As String = "Delete From WLPView_PlotSeries Where PVPAuto = ?"
Private Const SQL_DELETE_GRADIENT_POINT_BY_GRADIENT_ID As String = "Delete From WLPView_GradientPoints Where PVGAuto = ?"
Private Const SQL_CHANGE_PRESSURE_VIEW_OWNER As String = "Update WLPView Set UserID = ? Where UserID = ?"
'

'Abstract   : Check whether a user has Pressure View
Public Function DoesUserHavePressureView(ByRef User As clsLogin) As Boolean
    
    Dim cmd As ADODB.Command
    Set cmd = CreateCommandWithGuidParameter(SQL_SELECT_PRESSURE_VIEW_COUNT_BY_USER_ID, User.UserID)
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordsetFromCommand(cmd)
    Set cmd = Nothing
    
    If adr.BOF Or adr.EOF Then
        Exit Function
    End If
    
    DoesUserHavePressureView = (adr(0) > 0)
    
End Function

'Abstract   : Delete all pressure view belongs to a user
Public Sub DeleteUserPressureView(ByRef User As clsLogin)
    
    'Prepare command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_PRESSURE_VIEW_ID_BY_USER_ID
    cmd.Parameters.Append cmd.CreateParameter("UserId", adGUID, adParamInput, 16, User.UserID)
    
    'Open recordset
    Dim adrViews As ADODB.Recordset
    Set adrViews = New ADODB.Recordset
    adrViews.CursorLocation = adUseClient
    adrViews.Open cmd, , adOpenStatic, adLockBatchOptimistic
    
    If adrViews.State <> adStateOpen Then
        Exit Sub
    End If
    
    'Delete each pressure view
    Do While Not adrViews.EOF
        DeletePressureView Trim$(adrViews.Fields("PVAuto") & "")
        adrViews.MoveNext
    Loop
    
    'Clean up
    adrViews.Close
    Set adrViews = Nothing
    
End Sub

'Abstract   : Change ownership of all pressure views belong to a user
Public Sub ChangePressureViewOwner(ByRef FromUser As clsLogin, ByRef ToUser As clsLogin)
        
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.CommandText = SQL_CHANGE_PRESSURE_VIEW_OWNER
    cmd.ActiveConnection = Database.Connection
    cmd.Parameters.Append cmd.CreateParameter("ToUserId", adGUID, adParamInput, 16, ToUser.UserID)
    cmd.Parameters.Append cmd.CreateParameter("FromUserId", adGUID, adParamInput, 16, FromUser.UserID)
    cmd.Execute
    Set cmd = Nothing
    
End Sub

'Abstract   : Delete pressure view and all of it's child objects
Public Sub DeletePressureView(ByVal PressureViewID As String)
        
    DeleteFont PressureViewID
    DeleteText PressureViewID
    DeleteLine PressureViewID
    DeleteDataRun PressureViewID
    DeletePlot PressureViewID
    DeleteGradient PressureViewID
    ExecuteCommandWithGuidParamater SQL_DELETE_PRESSURE_VIEW_BY_ID, PressureViewID

End Sub

Private Sub DeleteFont(ByVal PressureViewID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_FONT_BY_PRESSURE_VIEW_ID, PressureViewID
End Sub

Private Sub DeleteText(ByVal PressureViewID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_TEXT_BY_PRESSURE_VIEW_ID, PressureViewID
End Sub

Private Sub DeleteLine(ByVal PressureViewID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_LINE_BY_PRESSURE_VIEW_ID, PressureViewID
End Sub

Private Sub DeleteDataRun(ByVal PressureViewID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_DATA_RUN_BY_PRESSURE_VIEW_ID, PressureViewID
End Sub

Private Sub DeletePlot(ByVal PressureViewID As String)
    
    'Get all plots belong to pressure view
    Dim cmd As ADODB.Command
    Set cmd = CreateCommandWithGuidParameter(SQL_SELECT_PLOT_ID_BY_PRESSURE_VIEW_ID, PressureViewID)
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordsetFromCommand(cmd)
    
    'Delete plot series and plot axes belong to all plots
    Do While Not adr.EOF
        ExecuteCommandWithGuidParamater SQL_DELETE_PLOT_SERIES_BY_PLOT_ID, Trim$(adr.Fields("PVPAuto") & "")
        ExecuteCommandWithGuidParamater SQL_DELETE_PLOT_AXIS_BY_PLOT_ID, Trim$(adr.Fields("PVPAuto") & "")
        adr.MoveNext
    Loop
    
    'Delete plot
    ExecuteCommandWithGuidParamater SQL_DELETE_PLOT_BY_PRESSURE_VIEW_ID, PressureViewID
    
End Sub

Private Sub DeletePlotSeries(ByVal PlotID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_PLOT_SERIES_BY_PLOT_ID, PlotID
End Sub

Private Sub DeletePlotAxis(ByVal PlotID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_PLOT_AXIS_BY_PLOT_ID, PlotID
End Sub

Private Sub DeleteGradient(ByVal PressureViewID As String)
    
    'Delete gradient point
    Dim cmd As ADODB.Command
    Set cmd = CreateCommandWithGuidParameter(SQL_SELECT_GRADIENT_ID_BY_PRESSURE_VIEW_ID, PressureViewID)
    Dim adr As ADODB.Recordset
    Set adr = GetDisconnectedRecordsetFromCommand(cmd)
    Do While Not adr.EOF
        ExecuteCommandWithGuidParamater SQL_DELETE_GRADIENT_POINT_BY_GRADIENT_ID, Trim$(adr.Fields("PVGAuto") & "")
        adr.MoveNext
    Loop
    
    'Delete Gradient
    ExecuteCommandWithGuidParamater SQL_DELETE_GRADIENT_BY_PRESSURE_VIEW_ID, PressureViewID
    
End Sub

Private Sub DeleteGradientPoints(ByVal GradientID As String)
    ExecuteCommandWithGuidParamater SQL_DELETE_GRADIENT_POINT_BY_GRADIENT_ID, GradientID
End Sub

'Abstract   : A generic method to execute an ADO command with single Guid parameter
Private Sub ExecuteCommandWithGuidParamater(ByRef CommandText As String, ByVal ID As String)
    
    Dim cmd As ADODB.Command
    Set cmd = CreateCommandWithGuidParameter(CommandText, ID)
    cmd.Execute
    
End Sub

Private Function CreateCommandWithGuidParameter(ByRef CommandText As String, ByVal ID As String) As ADODB.Command
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = CommandText
    cmd.Parameters.Append cmd.CreateParameter("SomeID", adGUID, adParamInput, 16, ID)
    Set CreateCommandWithGuidParameter = cmd
    
End Function

Private Function GetDisconnectedRecordsetFromCommand(ByRef Command As ADODB.Command) As Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open Command, , adOpenStatic, adLockBatchOptimistic
    adr.ActiveConnection = Nothing
    Set GetDisconnectedRecordsetFromCommand = adr
    
End Function
