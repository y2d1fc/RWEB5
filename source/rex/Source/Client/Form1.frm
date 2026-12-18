VERSION 5.00
Begin VB.Form Form1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "REX Demo"
   ClientHeight    =   4215
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9990
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4215
   ScaleWidth      =   9990
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   180
      TabIndex        =   4
      Top             =   3510
      Width           =   2235
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export Template"
      Height          =   435
      Left            =   180
      TabIndex        =   17
      Top             =   4170
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.CommandButton cmdGetNamedTemplates 
      Caption         =   "Get Named Templates"
      Height          =   435
      Left            =   180
      TabIndex        =   11
      Top             =   2070
      Width           =   2235
   End
   Begin VB.CommandButton cmdGetDataByTemplate 
      Caption         =   "Get Data By Template Name"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   180
      TabIndex        =   8
      Top             =   2550
      Width           =   2235
   End
   Begin VB.CommandButton cmdProcess 
      Caption         =   "Process Template"
      Height          =   615
      Left            =   180
      TabIndex        =   6
      Top             =   3510
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.CommandButton cmdShowTemplateByName 
      Caption         =   "Show Template By Name"
      Height          =   435
      Left            =   180
      TabIndex        =   5
      Top             =   3030
      Width           =   2235
   End
   Begin VB.CommandButton cmdShowNew 
      Caption         =   "Show New Dialog"
      Height          =   435
      Left            =   180
      TabIndex        =   0
      ToolTipText     =   "Start REX in new template dialog"
      Top             =   150
      Width           =   2235
   End
   Begin VB.CommandButton cmdGetSystemTemplates 
      Caption         =   "Get System Templates"
      Height          =   435
      Left            =   180
      TabIndex        =   3
      Top             =   1590
      Width           =   2235
   End
   Begin VB.CommandButton cmdShowTemplate 
      Caption         =   "Show Template By ID"
      Height          =   435
      Left            =   180
      TabIndex        =   2
      ToolTipText     =   "Open REX by passing a template ID as an argument"
      Top             =   1110
      Width           =   2235
   End
   Begin VB.CommandButton cmdShowExport 
      Caption         =   "Show Open Dialog"
      Height          =   435
      Left            =   180
      TabIndex        =   1
      ToolTipText     =   "Start REX in open template dialog"
      Top             =   630
      Width           =   2235
   End
   Begin VB.Label Label1 
      Caption         =   $"Form1.frx":000C
      Height          =   585
      Index           =   7
      Left            =   2520
      TabIndex        =   16
      Top             =   3510
      Visible         =   0   'False
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to open a template by passing it's name. The template to be opened should be exist in Named Template folder."
      Height          =   405
      Index           =   6
      Left            =   2520
      TabIndex        =   15
      Top             =   3060
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to get data from a template by passing it's name. The template should be exist in Named Template folder."
      Height          =   375
      Index           =   5
      Left            =   2520
      TabIndex        =   14
      Top             =   2610
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to get a list of named templates (the ones we could process silently without showing user interface by passing it's name)."
      Height          =   435
      Index           =   4
      Left            =   2520
      TabIndex        =   13
      Top             =   2100
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to get a list of system templates."
      Height          =   255
      Index           =   3
      Left            =   2520
      TabIndex        =   12
      Top             =   1710
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to open a template by passing it's ID."
      Height          =   255
      Index           =   2
      Left            =   2520
      TabIndex        =   10
      Top             =   1230
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to start REX in OpenTemplate dialog."
      Height          =   255
      Index           =   1
      Left            =   2520
      TabIndex        =   9
      Top             =   750
      Width           =   7305
   End
   Begin VB.Label Label1 
      Caption         =   "Click to start REX in New Template dialog."
      Height          =   255
      Index           =   0
      Left            =   2520
      TabIndex        =   7
      Top             =   270
      Width           =   7305
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Sample usage:
'Dim objQry As RWebQry.QueryExport
'Set objQry = New RWebQry.QueryExport
'objQry.Init strRWebConnection, strQueryConnection, strUserID, UnitTypeImperial, strWell
'objQry.ShowExport DialogNew


Option Explicit

Private objQry As QueryExport

Public Property Let QueryExport(ByRef Value As PDSIQry.QueryExport)
    Set objQry = Value
End Property

Private Sub cmdExit_Click()
    
    Unload Me
    
End Sub

Private Sub cmdExport_Click()
    
    On Error Resume Next
    
    Dim strID As String
    strID = InputBox("Template ID:")
    
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = objQry.GetTemplateManager()
    
    Dim objTemplate As Template
    Set objTemplate = objTemplateManager.GetTemplateByID(strID)
    
    objTemplateManager.ExportTemplateToFile objTemplate, "C:/Export.xml"
    Set objTemplateManager = Nothing
    Set objTemplate = Nothing
    
End Sub

Private Sub cmdGetDataByTemplate_Click()
    
    On Error GoTo ErrorHandler
    
    Dim strTemplateName As String
    strTemplateName = InputBox("Template name:", "Input Template Name", "My Wireline Query")
    
    If strTemplateName = "" Then
        Exit Sub
    End If
    
    Dim adr As Object
    Set adr = objQry.GetDataFromTemplateName(strTemplateName)
    
    Dim strMsg As String, i As Integer
    Do While Not adr.EOF
        For i = 0 To adr.Fields.Count - 1
            If i > 0 Then
                strMsg = strMsg & ", "
            End If
            strMsg = strMsg & adr.Fields(i).Value
        Next i
        strMsg = strMsg & vbCrLf
        adr.MoveNext
    Loop
    
    MsgBox strMsg, vbInformation, "REX Demo"
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    
End Sub

Private Sub cmdGetNamedTemplates_Click()
    
    On Error GoTo ErrorHandler
    
    Dim Templates() As String
    Templates = objQry.GetSystemTemplates("Named Templates")
    
    Dim i As Integer, strResult As String
    strResult = "Available named templates are: "
    For i = LBound(Templates) To UBound(Templates)
        strResult = strResult & vbCrLf & Templates(i)
    Next i
    
    MsgBox strResult, vbInformation, "REX Demo"
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    
End Sub

Private Sub cmdGetSystemTemplates_Click()
    
    Dim Templates() As String
    Templates = objQry.GetSystemTemplates
    
    Dim i As Integer, strResult As String
    strResult = "Available system templates are: "
    For i = LBound(Templates) To UBound(Templates)
        strResult = strResult & vbCrLf & Templates(i)
    Next i
    
    MsgBox strResult, vbInformation, "REX Demo"
    
End Sub

Private Sub cmdProcess_Click()
    
    On Error GoTo ErrorHandler
    
    Dim strTemplateName As String
    strTemplateName = InputBox("Template Name:", "Input Template Name", "My Wireline Query")
    
    If strTemplateName <> "" Then
        objQry.ProcessTemplate strTemplateName
        MsgBox "Process completed.", vbInformation, "REX Demo"
    End If
            
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    
End Sub

Private Sub cmdShowExport_Click()
    
    objQry.ShowExport DialogOpen

End Sub

Private Sub cmdShowNew_Click()
    
    objQry.ShowExport DialogNew
    
End Sub

Private Sub cmdShowTemplate_Click()
    
    On Error GoTo ErrorHandler
    
    Dim strTemplateID As String
    strTemplateID = InputBox("Template ID:", "Input Template ID", "{321B86E8-10DE-4554-8658-41331D5A28FE}")
    
    If strTemplateID <> "" Then
        objQry.ShowExportByTemplateID strTemplateID
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    
End Sub

Private Sub cmdShowTemplateByName_Click()
    
    On Error GoTo ErrorHandler
    
    Dim strTemplateName As String
    strTemplateName = InputBox("Template name:", "Input Template Name", "My Wireline Query")
    
    If strTemplateName = "" Then
        Exit Sub
    End If
    
    objQry.ShowExportByTemplateName strTemplateName
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, "Error"
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    'clean up
    Set objQry = Nothing
    
End Sub

