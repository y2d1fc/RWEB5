VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   7305
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   11400
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   525
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   11340
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.CheckBox Check2 
         Caption         =   "Show ML Gas"
         Height          =   270
         Left            =   10455
         TabIndex        =   6
         Top             =   90
         Width           =   1335
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Show Gas"
         Height          =   270
         Left            =   9195
         TabIndex        =   5
         Top             =   75
         Value           =   1  'Checked
         Width           =   1065
      End
      Begin VB.CommandButton Command3 
         Caption         =   "CopyToClipboard"
         Height          =   330
         Left            =   7470
         TabIndex        =   4
         Top             =   75
         Width           =   1530
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Refresh"
         Height          =   360
         Left            =   6225
         TabIndex        =   3
         Top             =   60
         Width           =   1065
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Show Well"
         Height          =   345
         Left            =   5010
         TabIndex        =   2
         Top             =   60
         Width           =   1020
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "Form1.frx":0000
         Left            =   210
         List            =   "Form1.frx":00A9
         TabIndex        =   1
         Text            =   "Combo1"
         Top             =   75
         Width           =   4605
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const Guid_Empty As String = "00000000-0000-0000-0000-000000000000"
Const AppName As String = "R-WEB SQL"
Private config As New Configuration.SettingFile
Private ConnectionString As String

Dim sWellId As String
Dim sHoleId As String
Dim sDatasource As String
Dim sUserSet As String
Dim sUsername As String
Dim sUnit As String

Dim WellSketch1 As WellGraphics.IWellSketch

Private Sub ShowWellSketch(HoleId As String)
    WellSketch1.CurrentWellId = sWellId 'Guid_Empty
    WellSketch1.CurrentHoleId = sHoleId   'Guid_Empty
    WellSketch1.CurrentUserSet = CInt(sUserSet)
    WellSketch1.CurrentDataSource = sDatasource '"EB77739C-B17D-11D5-A285-000039DC3080"
    WellSketch1.CurrentDisplayUnit = sUnit
    WellSketch1.CurrentUserName = sUsername '"Operations"

    WellSketch1.GasVisible = (Check1.Value = vbChecked)
    WellSketch1.MLGasVisible = (Check2.Value = vbChecked)
    
    WellSketch1.DrawWell sHoleId, ConnectionString
End Sub

Private Sub Check1_Click()
    WellSketch1.GasVisible = (Check1.Value = vbChecked)
End Sub

Private Sub Check2_Click()
    WellSketch1.MLGasVisible = (Check2.Value = vbChecked)
End Sub

Private Sub Command1_Click()
    'sHoleId = "{" & Combo1.Text & "}"
    sHoleId = Combo1.Text
    ShowWellSketch sHoleId
End Sub

Private Sub Command2_Click()
    WellSketch1.Refresh
End Sub

Private Sub Command3_Click()
    WellSketch1.CopyToClipboard
End Sub

Private Sub populateHoleIdList()
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.ConnectionString = ConnectionString
    adc.Open
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open "select holeId from tblSideTrack", adc, adOpenForwardOnly, adLockReadOnly
    
    Combo1.Clear
    Do While Not adr.EOF
        Combo1.AddItem "" & adr("holeId")
        adr.MoveNext
    Loop
    
End Sub

Private Sub Form_Load()
    Dim obj As New WellSketchObject
    Set WellSketch1 = obj.CreateWellSketch("WellSketch1")
    
    
    config.OpenSettingsRS ""
    ConnectionString = config.GetSettingFromRS("R-WEB SQL", "Settings", "Connection String")
    
    
    sWellId = config.GetSettingFromRS(AppName, "Settings", "Current Well")
    sHoleId = config.GetSettingFromRS(AppName, "Settings", "Current Hole")
    sDatasource = config.GetSettingFromRS(AppName, "Settings", "Datasource")
    sUserSet = config.GetSettingFromRS(AppName, "Settings", "UserSet")
    sUsername = config.GetSettingFromRS(AppName, "Settings", "UserName")
    sUnit = config.GetSettingFromRS(AppName, "Settings", "UnitOfMeasure")
    
    
    ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=BEAST;User ID=RWEB_Login;Password=power;Initial Catalog=RWEBApache;Data Provider=SQLOLEDB"
    sHoleId = "{A58C7EA7-BF1B-4E2D-A666-9703AD841A60}"
    sWellId = "{E31D8F12-0A64-4E75-9EA1-8A7A801BAF3E}" 'Guid_Empty
    sUserSet = 1
    sDatasource = "{EB77739C-B17D-11D5-A285-000039DC3080}"
    sUnit = "ImperialUnits_Id"
    sUsername = "Operations"

    populateHoleIdList
    
    ShowWellSketch sHoleId

End Sub

Private Sub Form_Resize()
    On Error Resume Next
     
    WellSketch1.Top = Picture1.Height
    WellSketch1.Left = 0
    WellSketch1.Width = Me.ScaleWidth
    WellSketch1.Height = Me.ScaleHeight - Picture1.Height
End Sub


Private Sub WellSketch1_BitmapCopied(ByVal Sender As Object, ByVal e As WellGraphics.BitmapCopiedEventArgs)
    'Picture2.Picture = e.Bitmap
End Sub

Private Sub WellSketch1_BitRunDataSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_CoringSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_CuttingSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_GasPropertiesClicked(ByVal Sender As Object)
    MsgBox "GasPropertiesClicked"
End Sub

Private Sub WellSketch1_LessonLearnedSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_LoggingSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_LogSelected(ByVal Sender As Object, ByVal e As WellGraphics.LogSelectedEventArgs)
    MsgBox e.LogName & " log is selected"
End Sub

Private Sub WellSketch1_LWDRunDataSelected(ByVal Sender As Object, ByVal e As WellGraphics.DataSelectedEventArgs)
    MsgBox e.LogName & " data selected"
End Sub

Private Sub WellSketch1_StatusChanged(ByVal Sender As Object, ByVal e As WellGraphics.StatusChangedEventArgs)
    MsgBox e.Message
End Sub

