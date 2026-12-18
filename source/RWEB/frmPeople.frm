VERSION 5.00
Begin VB.Form frmPeople 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select People"
   ClientHeight    =   4050
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3765
   HelpContextID   =   49
   Icon            =   "frmPeople.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4050
   ScaleWidth      =   3765
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAddEdit 
      Caption         =   "Add/Edit..."
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Top             =   3540
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   2550
      TabIndex        =   3
      Top             =   3540
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   3540
      Width           =   1095
   End
   Begin VB.ListBox lstPeople 
      Height          =   3270
      IntegralHeight  =   0   'False
      Left            =   90
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   120
      Width           =   3555
   End
End
Attribute VB_Name = "frmPeople"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 49
Option Explicit

Public Enum PeopleType
    ptEngineer = 1
    ptWitness = 2
End Enum


Public bPeopleOK As Boolean
Public sPeople As String

Private sTempPeople As String
Private bInTemp As Boolean
Private lPeopleType As Long


Private Sub cmdAddEdit_Click()
Dim lVar As Long

    bInTemp = True
    
    For lVar = 0 To lstPeople.ListCount - 1
        If lstPeople.Selected(lVar) = True Then
            If Len(sTempPeople) > 0 Then
                sTempPeople = sTempPeople & ", "
            End If
            sTempPeople = sTempPeople & lstPeople.List(lVar)
        End If
    Next lVar
    
    ShowStatus ("Loading Personnel form for " & Trim(Current.Well.Name) & "...")
    Screen.MousePointer = vbHourglass
    'SaveGeo
    Load frmPOBList
    frmPOBList.Initialise
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    frmPOBList.Show vbModal
    
    ReleaseObject frmPOBList
    
    Screen.MousePointer = vbHourglass
    
    SetupRecordSet
    ShowPeople lPeopleType, sTempPeople

exit_sub:
    bInTemp = False
    ShowStatus ("")
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdAddEdit_Click"
  Resume exit_sub
End Sub


Private Sub cmdCancel_Click()
    bPeopleOK = False
    Unload Me
End Sub


Private Sub cmdOK_Click()
Dim lVar As Long

    For lVar = 0 To lstPeople.ListCount - 1
        If lstPeople.Selected(lVar) = True Then
            If Len(sPeople) > 0 Then
                sPeople = sPeople & ", "
            End If
            sPeople = sPeople & lstPeople.List(lVar)
        End If
    Next lVar

    bPeopleOK = True
    Unload Me
End Sub


Private Sub Form_Load()
'Dim rs As ADODB.Recordset
'Dim sSQL As String

   FontFormControls Me

 cmdAddEdit.Enabled = bWriteOK

 SetupRecordSet
 
 bPeopleOK = False
End Sub


Private Sub SetupRecordSet()
Dim rs As ADODB.Recordset
Dim sSql As String

    'Read People list
    sSql = "SELECT DISTINCT SName,LEFT(FName,1) AS FName " _
        & " FROM People " _
        & " WHERE WellID = " & SqlChar(Current.Well.ID)

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    lstPeople.Clear
    
    If rs.State <> adStateClosed Then
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                lstPeople.AddItem rs!fNAME & ". " & rs!sName
                rs.MoveNext
            Loop
        End If
        
        If rs.State <> adStateClosed Then
            rs.Close
        End If
    End If

    ReleaseObject rs

End Sub


Public Sub ShowPeople(ByVal iPeople As PeopleType, ByVal sPeopleTxt As String)
Dim lVar As Long
Dim sPeopleArr() As String
Dim lPeople As Long
    
    lPeopleType = iPeople
    
    Select Case iPeople
        Case ptEngineer
            Me.Caption = "Select Engineers"
        Case ptWitness
            Me.Caption = "Select Witnesses"
    End Select
    
    For lVar = 0 To lstPeople.ListCount - 1
        lstPeople.Selected(lVar) = False
    Next lVar
    
    sPeopleArr = Split(sPeopleTxt, ",")
    
    For lPeople = 0 To UBound(sPeopleArr)
        For lVar = 0 To lstPeople.ListCount - 1
            If UCase(Trim(sPeopleArr(lPeople))) = UCase(lstPeople.List(lVar)) Then
                lstPeople.Selected(lVar) = True
                Exit For
            End If
        Next lVar
    Next lPeople
    
    'bUsingEngineer = True
    
    'lstPeople.Move txtLoggingAE(3).Left + Frame1.Left, txtLoggingAE(3).Top + Frame1.Top
    'lstPeople.TabIndex = cmdEngineer.TabIndex + 1
    
    bPeopleOK = False
    'sPeople = ""
    
    If bInTemp Then
        Exit Sub
    End If
    
    If lstPeople.ListCount = 0 Then
        MsgBox "No people have been entered into the system for selection.", vbInformation
        If bWriteOK = False Then
            Unload Me
        End If
    Else
        On Error Resume Next
        Show vbModal
        On Error GoTo 0
    End If
    
End Sub

