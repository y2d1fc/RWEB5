VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmWellDiaryAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Well Diary  "
   ClientHeight    =   4650
   ClientLeft      =   1455
   ClientTop       =   2250
   ClientWidth     =   7500
   ControlBox      =   0   'False
   HelpContextID   =   23
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4650
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Well Diary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7215
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   661
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   36777
      End
      Begin VB.TextBox txtEvent 
         Height          =   2415
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   1320
         Width           =   6855
      End
      Begin VB.Label Label6 
         Caption         =   "Event Description"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "Date and Time"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   1815
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   4200
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3600
      TabIndex        =   4
      Top             =   4200
      Width           =   1095
   End
End
Attribute VB_Name = "frmWellDiaryAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim isAdd As Boolean
Dim iActionx As Integer
' Return value = {OK,CANCEL}
Public RetVal As Integer
Public dDate As Date
Public tTime As Date
Public sEvent As String


Private Sub cmdAdd_Click()
Dim sError As String
    
    ' Validate this information
    sError = ValidateWellDiary()
    If Len(sError) = 0 Then
        ' No validation errors
        dDate = CDate(Format(dtpDate, "dd-MMM-yyyy"))
        tTime = CDate(Format(dtpDate, "HH:mm"))
        sEvent = txtEvent.Text
        ' Tell the calling function everything is hunky dory
        RetVal = ok
        Unload Me
    Else
        MsgBox (VERRORMSG & sError)
    End If

End Sub


Private Sub cmdCancel_Click()
    RetVal = Cancel
    Unload Me
End Sub


Private Function ValidateWellDiary()
    On Error Resume Next
    ' Plug Validation goes here
    ValidateWellDiary = ""
    
    ' Check if date is valid
  '  If Not (IsValidDate(txtDate.Text)) Then
  '      ValidateWellDiary = "Date" & VNOTDATE
  '      Call MoveToTextBox(txtDate)
  '  Else
  '      dDate = DateValue(txtDate.Text)
  '  End If
        
    dDate = Format(dtpDate, "dd-MMM-yyyy")
         
    ' Check if Time is valid
 '   If Not (IsValidDate(txtTime.Text)) Then
 '       ValidateWellDiary = "Time" & VNOTTIME
 '       Call MoveToTextBox(txtTime)
 '   Else
 '       tTime = TimeValue(txtTime.Text)
 '   End If

     tTime = Format(dtpDate, "HH:mm")

    'Check Event Memo Field
   ' If Not (Len(txtEvent.Text) > 0) Then
   '         txtEvent.Text = sEmptyMemo
   ' End If
   
End Function


Public Sub InitialiseAdd()
    On Error Resume Next
    ' We're adding a new Diary Event
    RetVal = ok
    isAdd = True
    cmdAdd.Caption = "Add"
    cmdCancel.Visible = True
    frmWellDiaryAE.Caption = "Well Diary - Add Event"
    ' Display the initial information on the form
    dtpDate = Now()
    txtEvent.Text = ""
    
 End Sub


Private Sub Form_Activate()
    txtEvent.SetFocus
End Sub


Public Sub InitialiseEdit()
    
   On Error Resume Next
   ' We're editing an existing Diary event
   RetVal = ok
   isAdd = False
   cmdAdd.Caption = "OK"
   'iActionx = cmdAdd.left
   cmdCancel.Visible = True
    
   If bWriteOK Then
      frmWellDiaryAE.Caption = "Edit Existing Event Record"
   Else
      frmWellDiaryAE.Caption = "View Existing Event Record"
   End If
    
   ' Display the initial information on the form
   dtpDate = CDate(dDate) + CDate(tTime)
'   txtTime.Text = Format(tTime, "hh:mm")
   txtEvent.Text = sEvent
  
End Sub


Private Sub Form_Load()

   FontFormControls Me
   
   dtpDate.Format = dtpCustom
   dtpDate.CustomFormat = "dd-MMM-yyyy HH:mm "
    
   'xCentre Me
    
   LockFormControls Me
   cmdCancel.Enabled = True
   
exit_sub:
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume exit_sub
        
End Sub

