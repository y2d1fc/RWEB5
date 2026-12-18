VERSION 5.00
Begin VB.Form Form1 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "WellCAD Connector Test"
   ClientHeight    =   4530
   ClientLeft      =   9255
   ClientTop       =   6945
   ClientWidth     =   9495
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   9495
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboHoleId 
      Height          =   315
      Left            =   3150
      TabIndex        =   12
      Top             =   3240
      Width           =   6135
   End
   Begin VB.ComboBox cboUserSet 
      Height          =   315
      ItemData        =   "Form1.frx":0000
      Left            =   3150
      List            =   "Form1.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   2820
      Width           =   2925
   End
   Begin VB.ComboBox Combo1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "Form1.frx":0004
      Left            =   3150
      List            =   "Form1.frx":0014
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2400
      Width           =   6135
   End
   Begin VB.Frame Frame1 
      Caption         =   "Connection String"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2115
      Left            =   90
      TabIndex        =   4
      Top             =   180
      Width           =   9165
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect..."
         Height          =   435
         Left            =   7350
         TabIndex        =   11
         Top             =   1560
         Width           =   1605
      End
      Begin VB.TextBox txtConnectionString 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   210
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   390
         Width           =   8685
      End
   End
   Begin VB.CommandButton Command4 
      Caption         =   "EXAMPLE WELL-1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   360
      TabIndex        =   3
      Top             =   4920
      Width           =   2595
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Start WellCad Connector..."
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   6690
      TabIndex        =   2
      Top             =   3720
      Width           =   2595
   End
   Begin VB.CommandButton Command2 
      Caption         =   "EXAMPLE WELL-2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   3270
      TabIndex        =   1
      Top             =   4950
      Width           =   2595
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   6300
      TabIndex        =   0
      Top             =   4950
      Visible         =   0   'False
      Width           =   2595
   End
   Begin VB.Label Label3 
      Caption         =   "Hole ID (optional):"
      Height          =   225
      Left            =   90
      TabIndex        =   10
      Top             =   3300
      Width           =   2715
   End
   Begin VB.Label Label2 
      Caption         =   "User Set (optional):"
      Height          =   225
      Left            =   90
      TabIndex        =   8
      Top             =   2850
      Width           =   2715
   End
   Begin VB.Label Label1 
      Caption         =   "Unit System:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   90
      TabIndex        =   7
      Top             =   2430
      Width           =   2955
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#Const DEVELOPMENT = -1

    Dim objApp As WellCAD.Application
    
    
#If DEVELOPMENT Then
    Dim objBoreHole As WellCAD.Borehole
    Dim objHeader As WellCAD.Header
    Dim objLithoLog As WellCAD.Log
#Else
    Dim objBoreHole As Object
    Dim objHeader As Object
    Dim objLithoLog As Object
#End If

Private adrUserSet As ADODB.Recordset

Private Sub Combo2_Change()

End Sub

Private Sub cmdConnect_Click()
    
    On Error GoTo ErrorHandler
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.ConnectionString = Trim$(txtConnectionString.Text)
    adc.Open
    
    'Populate hole list
    Dim strSql As String
    strSql = "Select HoleId From tblSideTrack"
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open strSql, adc, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    cboHoleId.Clear
    Do While Not adr.EOF
        cboHoleId.AddItem Trim$(adr("HoleId"))
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    strSql = "Select UserSetID, UserSetName From LU_UserSet Order By UserSetID"
    Set adrUserSet = New ADODB.Recordset
    adrUserSet.CursorLocation = adUseClient
    adrUserSet.Open strSql, adc, adOpenStatic, adLockReadOnly
    adrUserSet.ActiveConnection = Nothing
    
    cboUserSet.Clear
    Do While Not adrUserSet.EOF
        cboUserSet.AddItem Trim$(adrUserSet("UserSetName"))
        adrUserSet.MoveNext
    Loop
    
    adc.Close
    Set adc = Nothing
    
    Command3.Enabled = True
    
    Config.ConnectionString = Trim$(txtConnectionString.Text)
    Config.Save
    
    Exit Sub
    
ErrorHandler:
    MsgBox Err.Description, vbCritical
    Command3.Enabled = False
End Sub

Private Sub Command1_Click()
    
    Set objApp = New WellCAD.Application

    Set objBoreHole = objApp.OpenBorehole("C:\Program Files\Advanced Logic Technology\WellCAD\Samples\Copy Of Litholog.WCL")
    objBoreHole.SaveAs "C:\abcd.WCL"
    Set objHeader = objBoreHole.Header
    
    Set objLithoLog = GetLogByTitle("Lithology")
    If Not objLithoLog Is Nothing Then
        ClearLogData objLithoLog
    End If
'    objHeader.ItemText "COMPANY", "bla"
    
    Dim i As Integer
    For i = 0 To objHeader.NbOfItems
        'objHeader.ItemText i, "bla"
        Debug.Print objHeader.ItemName(i)
    Next i
    'objHeader.ItemText "COUNTRY :", "Indonesia"
    
    
    objApp.ShowWindow
    
    Set objBoreHole = Nothing
    Set objApp = Nothing
    
End Sub

Private Sub ClearLogData(ByVal Log As Object)

    Dim i As Integer
    For i = Log.NbOfData To 1 Step -1
        Log.RemoveLithoBed i
    Next i
    
End Sub

Private Function GetLogByTitle(ByVal Title As String)
    
    Dim intLogCount As Integer
    intLogCount = objBoreHole.NbOfLogs
    
    Dim objLog As Object ' WellCAD.Log
    Dim i As Integer
    For i = 0 To intLogCount - 1
        Set objLog = objBoreHole.Log(i)
        Debug.Print objLog.Name
        If objLog.Name = Title Then
            Set GetLogByTitle = objLog
            Exit Function
        End If
    Next i
    
End Function

Private Sub Command2_Click()
        
        'a58c7ea7-bf1b-4e2d-a666-9703ad841a60
        'e6cb7a83-5aa3-4ab4-81ff-db76de49aa38
    Dim objMngr As LogManager
    Set objMngr = CreateLogManager()
    objMngr.GenerateLog App.Path & "\rweb.wcl", "e6cb7a83-5aa3-4ab4-81ff-db76de49aa38", App.Path & "\example-well-2-log.wcl"

    Set objMngr = Nothing
    
End Sub

Private Sub Command3_Click()
    
    Dim objMngr As LogManager
    Set objMngr = CreateLogManager()
    
    objMngr.ShowDialog Trim$(Me.cboHoleId.Text)
    
End Sub

Private Function CreateLogManager() As LogManager

    Dim objMngr As LogManager
    Set objMngr = New LogManager
    
    Dim intUserSet As Integer
    intUserSet = 1
    If Not adrUserSet Is Nothing And Trim$(cboUserSet.Text) <> "" Then
        adrUserSet.MoveFirst
        adrUserSet.Filter = "UserSetName = '" + cboUserSet.Text + "'"
        If adrUserSet.RecordCount > 0 Then
            intUserSet = CInt(adrUserSet("UserSetID"))
        End If
    End If

    objMngr.Init Me.txtConnectionString.Text, GetUnitSystemId(Combo1.Text), intUserSet
    Set CreateLogManager = objMngr
    
End Function

Private Function GetUnitSystemId(ByVal UnitSystem As String) As String
    
    Select Case UnitSystem
        Case "Metric":
            GetUnitSystemId = "MetricUnits_Id"
        Case "Imperial":
            GetUnitSystemId = "ImperialUnits_Id"
        Case "API":
            GetUnitSystemId = "API_Units_Id"
        Case "Custom":
            GetUnitSystemId = "CustomUnits_Id"
    End Select
    
End Function

Private Sub Command4_Click()
    
    Dim objMngr As LogManager
    Set objMngr = CreateLogManager()
    objMngr.GenerateLog App.Path & "\rweb.wcl", "e6cb7a83-5aa3-4ab4-81ff-db76de49aa38", App.Path & "\example-well-1-log.wcl"
    
    Set objMngr = Nothing
    
End Sub

Private Sub Form_Load()
    
    Config.Load
    
    Me.txtConnectionString.Text = Config.ConnectionString ' "Provider=SQLOLEDB;Data Source=WINDEV\RWEB;Initial Catalog=RWEB;Integrated Security=SSPI"
    Dim i As Integer
    For i = 1 To 3
        Me.cboUserSet.AddItem CStr(i)
    Next i
    
    Me.cboUserSet.AddItem "999"
    
End Sub
