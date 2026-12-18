VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form ToolbarButtonsDialog 
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   5775
   ClientLeft      =   2835
   ClientTop       =   3765
   ClientWidth     =   6015
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   6015
   ShowInTaskbar   =   0   'False
   Begin MSComctlLib.ListView ButtonsListView 
      Height          =   5655
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   9975
      View            =   2
      Arrange         =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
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
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "ToolbarButtonsDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private m_Result As Boolean
Private m_ButtonsChecked(1 To 27) As Boolean    'ARS-20130504 (add TvsD Button), ARS-20140514 (add FTIR button)

Public Property Get result() As Boolean
    result = m_Result
End Property

Public Property Get ButtonsChecked(index As Integer) As Boolean
    ButtonsChecked = m_ButtonsChecked(index)
End Property

Public Property Let ButtonsChecked(index As Integer, value As Boolean)
    m_ButtonsChecked(index) = value
    Dim li As ListItem
    Set li = ButtonsListView.ListItems(index)
    If li.CHECKED <> value Then li.CHECKED = value
End Property

Public Property Get AllButtons() As String
    Dim ret As String
    Dim X As Integer
    For X = 1 To UBound(m_ButtonsChecked) '25   'ARS-20130504
        ret = ret & m_ButtonsChecked(X) & "|"
    Next X
    AllButtons = ret
End Property

Public Property Let AllButtons(val As String)
    Dim AllVals() As String
    AllVals = Split(val, "|")
    Dim X As Integer
    For X = 1 To UBound(m_ButtonsChecked) '25   'ARS-20130504
        'ButtonsChecked(x) = AllVals(x - 1)
        'ARS-20130504
        If AllVals(X - 1) <> "" Then
            If X = 16 Or X = 17 Then
                ButtonsChecked(X) = False
            Else
                ButtonsChecked(X) = AllVals(X - 1)
            End If
        Else
            ButtonsChecked(X) = True
        End If
    Next X
End Property



Public Sub SetDefaults()
    Dim X As Integer
    For X = 1 To 23
        m_ButtonsChecked(X) = True
    Next X
    
    If FileExist(GetReporterPath) Then
        m_ButtonsChecked(24) = True
    End If
    If FileExist(GetWellCadPath) Then
        m_ButtonsChecked(25) = True
    End If
    
    'ARS-20130504
    If FileExist(GetTvsDPath) Then
        m_ButtonsChecked(26) = True
    End If
    
    If FileExist(GetTvsDPath) Then
        m_ButtonsChecked(27) = True
    End If
    
    m_ButtonsChecked(16) = False    'Separator
    m_ButtonsChecked(17) = False    'Detail Cut
    'end of ARS-20130504
    
End Sub

Private Sub ButtonsListView_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    If ButtonsChecked(Item.index) <> Item.CHECKED Then ButtonsChecked(Item.index) = Item.CHECKED
End Sub

Private Sub CancelButton_Click()
    m_Result = False
    Me.Hide
End Sub

Private Sub Form_Load()
    With ButtonsListView.ListItems
        .Clear
        .Add , "OpenWell", "Wells"
        .Add , "Separator1", "(Separator)"
        .Add , "EditWell", "Edit Well"
        .Add , "BitData", "Bit Data"
        .Add , "Cuttings", "Cuttings"
        .Add , "R_SWC", "R - SWC"
        .Add , "P_SWC", "P - SWC"
        .Add , "Coring", "Coring"
        .Add , "MorningReport", "6 AM"
        .Add , "Logging", "Logging"
        .Add , "Pressures", "Pressures"
        .Add , "LWD", "LWD"
        .Add , "Separator2", "(Separator)"
        .Add , "Sync", "Sync Data"
        .Add , "Separator4", "(Separator)"
        .Add , "DetailCut", "Detail Cut"
        .Add , "Separator3", "(Separator)"
        .Add , "Lessons", "Lessons"
        .Add , "DocLink", "Document"
        .Add , "Survey", "Surveys"
        .Add , "Discuss", "Discuss"
        .Add , "REX", "REX"
        .Add , "Separator5", "(Separator)"
        .Add , "Reporter", "Reporter"
        .Add , "WellCad", "WellCad"
        .Add , "TvsD", "Time vs Depth"      'ARS-20130504
        .Add , "FTIR", "GeoMin"               'ARS-20140514
    End With
End Sub

Private Sub Form_Resize()
    ButtonsListView.Width = Me.ScaleWidth - OKButton.Width - 240
    ButtonsListView.Height = Me.ScaleHeight
    OKButton.Left = Me.ScaleWidth - OKButton.Width - 120
    CancelButton.Left = Me.ScaleWidth - CancelButton.Width - 120
End Sub

Private Sub OKButton_Click()
    m_Result = True
    Me.Hide
End Sub
