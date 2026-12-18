VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmSurveyCopy 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Copy Survey"
   ClientHeight    =   3195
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
   Icon            =   "frmSurveyCopy.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtOrigSurvey 
      Height          =   315
      Left            =   1590
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   120
      Width           =   2595
   End
   Begin VB.CheckBox chkDefinitive 
      Alignment       =   1  'Right Justify
      Caption         =   "Definitive Survey"
      Height          =   285
      Left            =   90
      TabIndex        =   5
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox txtNewSurvey 
      Height          =   315
      Left            =   1590
      TabIndex        =   2
      Top             =   720
      Width           =   2595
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
   Begin MSComCtl2.DTPicker dtpSurveyDate 
      Height          =   315
      Left            =   1590
      TabIndex        =   4
      Top             =   1110
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "dd-MMM-yyyy"
      Format          =   73596931
      CurrentDate     =   37952
   End
   Begin TrueDBGrid80.TDBGrid dbContractorName 
      Height          =   315
      Left            =   1590
      OleObjectBlob   =   "frmSurveyCopy.frx":000C
      TabIndex        =   6
      Top             =   1500
      Width           =   2595
   End
   Begin VB.Label Label3 
      Caption         =   "Copy Survey"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   180
      Width           =   1425
   End
   Begin VB.Label Label2 
      Caption         =   "Survey Date"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1170
      Width           =   1305
   End
   Begin VB.Label Label4 
      Caption         =   "Service Company"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "New Survey Name"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   780
      Width           =   1425
   End
End
Attribute VB_Name = "frmSurveyCopy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public bOK As Boolean
Public sOriginalSurveyID As String
Public sOriginalSurveyName As String
Public dtSurveyDate As Date
Public bDefinitive As Boolean
Public sNewSurveyName As String
Public xCont As XArrayDB
Public sContractorID As String
'Public sNewSurveyID As String


Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub Form_Load()
   bOK = False
   FontFormControls Me
End Sub


Private Sub OKButton_Click()
   If Not ValidateSurvey Then
      Exit Sub
   End If
   
   bOK = True
   
   sNewSurveyName = txtNewSurvey.Text
   dtSurveyDate = dtpSurveyDate.Value
   If chkDefinitive.Value = vbChecked Then
      bDefinitive = True
   End If
   sContractorID = dbContractorName.Columns(0).Value
   Unload Me
End Sub


Public Sub Init_Form()
   txtOrigSurvey.Text = sOriginalSurveyName
   dtpSurveyDate.Value = dtSurveyDate
   
   LoadContractorData
'   xCont(0, 0) = ""
'   Set dbContractorName.Array = xCont
'   dbContractorName.Rebind

    'Set xCont = New XArrayDB
    'xCont.ReDim 0, 0, 0, 0
    'xCont(0, 0) = ""
    Set dbContractorName.Array = xCont
    dbContractorName.Rebind

End Sub


Function ValidateSurvey() As Boolean
Dim sErrMsg As String
Dim sMsg As String
Dim oCtrl As Control
Dim lblnValidationOK As Boolean

   On Error GoTo err_handler

   lblnValidationOK = True
   
   If Len(txtNewSurvey.Text) > 100 Then
      sErrMsg = "The Survey Name is too long (max 100 characters)."
      Set oCtrl = txtNewSurvey
   ElseIf Not IsValidMandatory(txtNewSurvey.Text) Then
      sErrMsg = "The Survey Name" & VMANDATORY
      Set oCtrl = txtNewSurvey
   
   ElseIf Not IsValidMandatory(dbContractorName.Columns(0).Text) Then
      sErrMsg = "The Service Company" & VMANDATORY
      Set oCtrl = dbContractorName
   End If
   
   If sErrMsg <> "" Then
      'bHasError = True
      lblnValidationOK = False
      MsgBox VERRORMSG & sErrMsg, vbOKOnly + vbExclamation, "Survey"
      oCtrl.SetFocus
   End If
   
exit_function:
'   RWEB_Close
   ReleaseObject oCtrl
   ValidateSurvey = lblnValidationOK
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ValidateSurvey()"
   Resume exit_function
Resume

End Function


Private Sub LoadContractorData()
    Dim rs_Contractor As ADODB.Recordset
    Dim sSQL As String
    Dim cItem As TrueDBGrid80.ValueItem
    
    On Error GoTo err_handler
    
    InitGridCombo dbContractorName
    
    'Set contractors name and address columns
    sSQL = "SELECT DISTINCT MC.ContractorID, MC.ContractorName " _
        & " FROM (LU_MasterContractors MC INNER JOIN LU_ContractorTypeLink CT ON MC.ContractorID = CT.ContractorID) " _
        & " ORDER BY MC.ContractorName "
    
    Set rs_Contractor = New ADODB.Recordset
    rs_Contractor.CursorLocation = adUseClient
    RWEB_Open
    rs_Contractor.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_Contractor.ActiveConnection = Nothing
    RWEB_Close
    
    dbContractorName.Columns(0).ValueItems.Clear
    Set cItem = New TrueDBGrid80.ValueItem
    If rs_Contractor.RecordCount > 0 Then
        rs_Contractor.MoveFirst
        While Not rs_Contractor.EOF
            cItem.Value = rs_Contractor!ContractorID
            cItem.DisplayValue = rs_Contractor!contractorName
            dbContractorName.Columns(0).ValueItems.Add cItem
            rs_Contractor.MoveNext
        Wend
    End If

exit_sub:
    Set rs_Contractor = Nothing
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, Me.Name & ".LoadContractorData"
    Resume exit_sub
  
End Sub


