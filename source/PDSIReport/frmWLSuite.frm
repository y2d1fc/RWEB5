VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmWLSuite 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Wireline Logging Suite"
   ClientHeight    =   5355
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8595
   Icon            =   "frmWLSuite.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5355
   ScaleWidth      =   8595
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView ListView1 
      Height          =   2355
      Left            =   120
      TabIndex        =   2
      Top             =   150
      Width           =   5745
      _ExtentX        =   10134
      _ExtentY        =   4154
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   2700
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3300
      TabIndex        =   0
      Top             =   2700
      Width           =   1215
   End
End
Attribute VB_Name = "frmWLSuite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bOK As Boolean
Public sWHAutoID As String
Public sWRAutoID As String
Public bSelectRun As Boolean

Dim mMouseDownX As Single
Dim mMouseDownY As Single


Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub Form_Load()
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim oListItem As MSComctlLib.ListItem
Dim sCurWHAuto As String
Dim sCurWRAuto As String

   bOK = False
   
   sCurWHAuto = ""
   sCurWRAuto = ""
   
   With ListView1 'lvwTemplates
      .Appearance = cc3D
      .FullRowSelect = True
      .HideSelection = False
      .BorderStyle = ccNone
      .GridLines = True
      
      '.View = lvwList
      '.View = lvwIcon
      .View = lvwReport
      '.HideColumnHeaders = True
      
      .Width = Me.ScaleWidth - (Screen.TwipsPerPixelY * 7) - (Screen.TwipsPerPixelY * 7)
      
      If bSelectRun Then
         Me.Caption = "Select Logging Suite / Run"
      End If
      
      If Not bSelectRun Then
         .ColumnHeaders.Add , , "Date", .Width * 0.2  '- (Screen.TwipsPerPixelX * 4)
         '.ColumnHeaders(1).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Suite", .Width * 0.15
         .ColumnHeaders(2).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Depth Ref", .Width * 0.2
         .ColumnHeaders(3).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Date Start", .Width * 0.2
         .ColumnHeaders(4).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Date End", .Width * 0.2
         .ColumnHeaders(5).Alignment = lvwColumnCenter
      Else
         .ColumnHeaders.Add , , "Date", .Width * 0.15  '- (Screen.TwipsPerPixelX * 4)
         '.ColumnHeaders(1).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Suite", .Width * 0.1
         .ColumnHeaders(2).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Run", .Width * 0.1
         .ColumnHeaders(3).Alignment = lvwColumnCenter
         .ColumnHeaders.Add , , "Tool String", .Width * 0.36
         .ColumnHeaders(4).Alignment = lvwColumnLeft
         .ColumnHeaders.Add , , "Depth From", .Width * 0.12
         .ColumnHeaders(5).Alignment = lvwColumnRight
         .ColumnHeaders.Add , , "Depth To", .Width * 0.12
         .ColumnHeaders(6).Alignment = lvwColumnRight
      End If
   End With
   
   RWEB_Open
   
  'sSQL = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, " _
      & "     Date_End, ContractorTypeLinkID, Engineers, Witnesses, Bit_Size, " _
      & "     Drillers_Depth, Loggers_Depth, Drillers_Shoe_Depth, Loggers_Shoe_Depth, " _
      & "     Survey_Type, Surface_Temp, Sea_Bed_Temp, Max_BHT_Temp, Max_BHT_depth, " _
      & "     ExBHT , ExBHTMethod, GeoGradient, Max_Deviation, Deviation_Depth, " _
      & "     Unit_Number, Unit_Type, Hole_Problems, Comments, Loggers_DepthTVD  "
   If Not bSelectRun Then
      sSQL = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, Date_End"
      sSQL = sSQL & " FROM Wireline_Header_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " ORDER BY Dates, Suite"
   Else
      sSQL = "SELECT Wireline_Header_Table.WHAuto, HoleID, [Dates], Suite, WRAuto, Run_Number, Tool_String, Log_From_Depth, Log_To_Depth"
      sSQL = sSQL & " FROM Wireline_Header_Table, Wireline_Run_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto"
      sSQL = sSQL & " ORDER BY Dates, Suite, Wireline_Run_Table.Seq,Run_Number"
   End If
   
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         'Set oListItem = lvwTemplates.ListItems.Add(, oRS.Fields("TemplateID").Value, oRS.Fields("TemplateName").Value)
         'Set oListItem = ListView1.ListItems.Add(, oRS.Fields("WHAuto").Value, oRS.Fields("Suite").Value)
         If Not bSelectRun Then
            Set oListItem = ListView1.ListItems.Add(, , Format(oRS.Fields("Dates").Value, "dd-Mmm-yyyy"))
            oListItem.ListSubItems.Add , oRS.Fields("WHAuto").Value, oRS.Fields("Suite").Value   '
            oListItem.ListSubItems.Add , , oRS.Fields("Depth_Ref").Value   '
            If Not IsNull(oRS.Fields("Date_Start").Value) Then
               oListItem.ListSubItems.Add , , Format(oRS.Fields("Date_Start").Value, "dd-Mmm-yyyy")   '
            Else
               oListItem.ListSubItems.Add , , ""
            End If
            
            If Not IsNull(oRS.Fields("Date_End").Value) Then
               oListItem.ListSubItems.Add , , Format(oRS.Fields("Date_End").Value, "dd-Mmm-yyyy")   '
            Else
               oListItem.ListSubItems.Add , , ""
            End If
         Else
            'Set oListItem = ListView1.ListItems.Add(, , Format(oRS.Fields("Dates").Value, "dd-Mmm-yyyy"))
            If oRS.Fields("WHAuto").Value <> sCurWHAuto Then
               Set oListItem = ListView1.ListItems.Add(, , Format(oRS.Fields("Dates").Value, "dd-Mmm-yyyy"))
               sCurWHAuto = oRS.Fields("WHAuto").Value
               oListItem.ListSubItems.Add , sCurWHAuto, oRS.Fields("Suite").Value     '
            Else
               Set oListItem = ListView1.ListItems.Add(, , "")
               oListItem.ListSubItems.Add , sCurWHAuto, ""
            End If
            
            'oListItem.ListSubItems.Add , oRS.Fields("WRAuto").Value, oRS.Fields("Run_Number").Value    '
            If oRS.Fields("WRAuto").Value <> sCurWRAuto Then
               sCurWRAuto = oRS.Fields("WRAuto").Value
               oListItem.ListSubItems.Add , sCurWRAuto, oRS.Fields("Run_Number").Value      '
            Else
               oListItem.ListSubItems.Add , sCurWRAuto, ""
            End If
            
            If Not IsNull(oRS.Fields("Tool_String").Value) Then
               oListItem.ListSubItems.Add , , oRS.Fields("Tool_String").Value   '
            Else
               oListItem.ListSubItems.Add , , ""
            End If
            
            If Not IsNull(oRS.Fields("Log_From_Depth").Value) Then
               oListItem.ListSubItems.Add , , Format(oRS.Fields("Log_From_Depth").Value, "0.0")  '
            Else
               oListItem.ListSubItems.Add , , ""
            End If
            If Not IsNull(oRS.Fields("Log_To_Depth").Value) Then
               oListItem.ListSubItems.Add , , Format(oRS.Fields("Log_To_Depth").Value, "0.0")  '
            Else
               oListItem.ListSubItems.Add , , ""
            End If
         End If
         oRS.MoveNext
      Loop
   End If
   
   If ListView1.ListItems.Count > 0 Then
      ListView1.ListItems(1).Selected = True
      OKButton.Enabled = True
   Else
      OKButton.Enabled = False
   End If
   
   RWEB_Close
   
End Sub


Private Sub Form_Resize()
   CancelButton.Left = Me.ScaleWidth - CancelButton.Width - (Screen.TwipsPerPixelX * 7)
   CancelButton.Top = Me.ScaleHeight - CancelButton.Height - (Screen.TwipsPerPixelY * 7)
   
   OKButton.Top = CancelButton.Top
   OKButton.Left = CancelButton.Left - OKButton.Width - (Screen.TwipsPerPixelX * 7)
   
   ListView1.Left = (Screen.TwipsPerPixelX * 7)
   ListView1.Width = Me.ScaleWidth - ListView1.Left - (Screen.TwipsPerPixelY * 7)
   ListView1.Top = (Screen.TwipsPerPixelY * 7)
   ListView1.Height = OKButton.Top - ListView1.Top - (Screen.TwipsPerPixelY * 7)
   
   'ListView1.ColumnHeaders(1).Width = ListView1.Width - (Screen.TwipsPerPixelX * 6)
End Sub


Private Sub ListView1_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub ListView1_DblClick()

   ListView1.DropHighlight = ListView1.HitTest(mMouseDownX, mMouseDownY)
       
   'Make sure we are over a Node
   If Not ListView1.DropHighlight Is Nothing Then
      ListView1.SelectedItem = ListView1.HitTest(mMouseDownX, mMouseDownY)
   
      OKButton_Click
      'bOK = True
      'sWHAutoID = ListView1.SelectedItem.Key
      'If bSelectRun Then
      '   sWRAutoID = ListView1.SelectedItem.ListSubItems(2).Key
      'End If
      '
      'Unload Me
   
   End If
End Sub


Private Sub ListView1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
   mMouseDownX = x
   mMouseDownY = y
End Sub


Private Sub OKButton_Click()
   bOK = True
   'sWHAutoID = ListView1.SelectedItem.Key
   sWHAutoID = ListView1.SelectedItem.ListSubItems(1).Key
   sWRAutoID = ""
   
   If bSelectRun Then
      sWRAutoID = ListView1.SelectedItem.ListSubItems(2).Key
   End If
   
   Unload Me
End Sub
