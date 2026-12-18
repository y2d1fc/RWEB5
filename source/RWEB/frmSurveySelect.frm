VERSION 5.00
Begin VB.Form frmSurveySelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Survey"
   ClientHeight    =   3465
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   Icon            =   "frmSurveySelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3465
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstSurvey 
      Height          =   3270
      IntegralHeight  =   0   'False
      Left            =   60
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   60
      Width           =   3555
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
Attribute VB_Name = "frmSurveySelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bSurveyOK As Boolean
Public colSurveySelected As Collection
Public sCurrentGraph As String

Dim sSurveyArr() As String


'Public sPeople As String

'Private sTempPeople As String
'Private bInTemp As Boolean
'Private lPeopleType As Long


Private Sub CancelButton_Click()
    bSurveyOK = False
    Unload Me
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Dim sSql As String

      
   SetupRecordSet
   
   bSurveyOK = False
End Sub


Private Sub SetupRecordSet()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sCurrentGraphArr() As String
Dim lVar As Long
Dim oItem As MSComctlLib.ListItem

   sCurrentGraphArr = Split(sCurrentGraph, ",")
   For lVar = 0 To UBound(sCurrentGraphArr)
      sCurrentGraphArr(lVar) = Replace(sCurrentGraphArr(lVar), "'", "")
   Next
   
   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " ORDER BY Survey_Date"

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    
    lstSurvey.Clear
    ReDim sSurveyArr(0)
    If rs.State <> adStateClosed Then
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
               lstSurvey.AddItem rs.fields("Survey_Name").value    '& ". " & rs!sName)
               ReDim Preserve sSurveyArr(UBound(sSurveyArr) + 1)
               sSurveyArr(UBound(sSurveyArr)) = rs.fields("Dir_Survey_ID").value
               If InStr(1, sCurrentGraph, rs.fields("Dir_Survey_ID").value) > 0 Then
                  'lstSurvey.List (lstSurvey.NewIndex)
                  lstSurvey.Selected(lstSurvey.NewIndex) = True
                  'lstSurvey.ListIndex
               End If
                rs.MoveNext
            Loop
        End If
        
'        If rs.State <> adStateClosed Then
'            rs.Close
'        End If
    End If

    ReleaseObject rs

End Sub


Public Sub ShowPeople(ByVal iPeople As PeopleType, ByVal sPeopleTxt As String)
'Dim lVar As Long
'Dim sPeopleArr() As String
'Dim lPeople As Long
'
'    lPeopleType = iPeople
'
'    Select Case iPeople
'        Case ptEngineer
'            Me.Caption = "Select Engineers"
'        Case ptWitness
'            Me.Caption = "Select Witnesses"
'    End Select
'
'    For lVar = 0 To lstPeople.ListCount - 1
'        lstPeople.Selected(lVar) = False
'    Next lVar
'
'    sPeopleArr = Split(sPeopleTxt, ",")
'
'    For lPeople = 0 To UBound(sPeopleArr)
'        For lVar = 0 To lstPeople.ListCount - 1
'            If UCase(Trim(sPeopleArr(lPeople))) = UCase(lstPeople.List(lVar)) Then
'                lstPeople.Selected(lVar) = True
'                Exit For
'            End If
'        Next lVar
'    Next lPeople
'
'    'bUsingEngineer = True
'
'    'lstPeople.Move txtLoggingAE(3).Left + Frame1.Left, txtLoggingAE(3).Top + Frame1.Top
'    'lstPeople.TabIndex = cmdEngineer.TabIndex + 1
'
'    bPeopleOK = False
'    'sPeople = ""
'
'    If bInTemp Then
'        Exit Sub
'    End If
'
'    If lstPeople.ListCount = 0 Then
'        MsgBox "No people have been entered into the system for selection.", vbInformation
'        If bWriteOK = False Then
'            Unload Me
'        End If
'    Else
'        On Error Resume Next
'        Show vbModal
'        On Error GoTo 0
'    End If
'
End Sub



Private Sub OKButton_Click()
Dim lVar As Long

   Set colSurveySelected = New Collection
   
   For lVar = 0 To lstSurvey.ListCount - 1
      If lstSurvey.Selected(lVar) = True Then
         colSurveySelected.Add sSurveyArr(lVar + 1)
      End If
    Next lVar

   If colSurveySelected.Count = 0 Then
      MsgBox "You must select something to Plot", vbExclamation, "Survey Selection"
      Exit Sub
   End If
   
   bSurveyOK = True
   Unload Me
End Sub
