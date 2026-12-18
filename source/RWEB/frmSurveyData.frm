VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmSurveyData 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Survey Data"
   ClientHeight    =   5496
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   11400
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5496
   ScaleWidth      =   11400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9480
      TabIndex        =   2
      Top             =   4800
      Width           =   1695
   End
   Begin VB.Data dsSD 
      Caption         =   "Data1"
      Connect         =   "Excel 8.0;"
      DatabaseName    =   "C:\My Documents\Well Data\Newfield\Jabiru-14_Survey_data.xls"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "ProposalPilot$"
      Top             =   4920
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame1 
      Caption         =   "Survey Data "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11175
      Begin TrueDBGrid80.TDBGrid tdbgSD 
         Bindings        =   "frmSurveyData.frx":0000
         Height          =   4215
         Left            =   120
         OleObjectBlob   =   "frmSurveyData.frx":0013
         TabIndex        =   1
         Top             =   240
         Width           =   10935
      End
   End
End
Attribute VB_Name = "frmSurveyData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ucfClone As DAO.Recordset ' Global UnboundColumnFetch clone
Dim ucfSurvey_Depth As field
Dim ucfInclination As field
Dim ucfAzimuth As field
Dim lCurrentSurvey As Long


Private Sub btnClose_Click()
Unload Me
End Sub

Private Sub Form_Load()
'Dim ucfClone as dao.recordset
Initialise
Set ucfClone = dsSD.Recordset.Clone()
Set ucfSurvey_Depth = ucfClone.Fields("Survey_Depth")
Set ucfInclination = ucfClone.Fields("Inclination")
Set ucfAzimuth = ucfClone.Fields("Azimuth")

End Sub

Private Sub Initialise()
Dim i As Integer
On Error Resume Next
    ' Ensure we're using the right database!
    dsSD.DatabaseName = sdbpathname
    lCurrentSurvey = frmSurveyHeader.dsSH.Recordset.Fields("SHAuto").Value
    frmSurveyData.Caption = sAppName & "  -  " & Trim(sWellName)
    dsSD.RecordSource = "SELECT [Survey Data Table].* FROM [Survey Data Table]" _
            & " WHERE ((([Survey Data Table].[SHAuto])= " & lCurrentSurvey & "))" _
            & " ORDER BY [Survey Data Table].[Survey_Depth]"
    dsSD.Refresh
    
    If Not dsSD.Recordset.EOF Then
           dsSD.Recordset.MoveFirst
    Else
        dsSD.Recordset.AddNew
        dsSD.Recordset.Fields("Survey_Depth").Value = 0
        dsSD.Recordset.Fields("Inclination").Value = 0
        dsSD.Recordset.Fields("Azimuth").Value = 0
        dsSD.Recordset.Update
        tdbgSD.Columns("TVD").Value = 0
        tdbgSD.Columns("Inclination").Value = 0
        tdbgSD.Columns("North").Value = 0
        tdbgSD.Columns("Rate of Build").Value = 0
        tdbgSD.Columns("Rate Of Turn").Value = 0
        tdbgSD.Columns("DogLeg").Value = 0
    End If
    
    tdbgSD.Rebind
    tdbgSD.Refresh
    Centre Me
End Sub


Private Sub tdbgSD_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 17 Then
    tdbgSD.EditActive = True
End If

End Sub

Private Sub tdbgSD_OnAddNew()
dsSD.Recordset.Fields("SHAuto").Value = lCurrentSurvey
End Sub

Private Sub tdbgSD_UnboundColumnFetch(Bookmark As Variant, ByVal Col As Integer, Value As Variant)
    ucfClone.Bookmark = Bookmark
'If tdbgSD.Row > 0 Then
    Select Case tdbgSD.Columns(Col).Caption
        Case "TVD"
            ' Calculate "Area" column of grid

            Value = ucfSurvey_Depth * ucfInclination
        Case "East"
            ' Calculate "Perimeter" column of grid
            Value = 2 * (ucfSurvey_Depth / ucfInclination)
    End Select
'End If

End Sub
