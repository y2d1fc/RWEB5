VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{38911DA0-E448-11D0-84A3-00DD01104159}#1.1#0"; "comct332.ocx"
Begin VB.Form frmReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RWEB Reporting"
   ClientHeight    =   7845
   ClientLeft      =   3975
   ClientTop       =   1935
   ClientWidth     =   12705
   Icon            =   "frmReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7845
   ScaleWidth      =   12705
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdMoveLeft 
      Height          =   345
      Left            =   7620
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   4800
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdMoveRight 
      Height          =   345
      Left            =   7620
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":034E
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4320
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin ComCtl3.CoolBar CoolBar1 
      Align           =   1  'Align Top
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12705
      _ExtentX        =   22410
      _ExtentY        =   661
      BandCount       =   1
      _CBWidth        =   12705
      _CBHeight       =   375
      _Version        =   "6.7.8988"
      MinHeight1      =   315
      Width1          =   2880
      NewRow1         =   0   'False
      AllowVertical1  =   0   'False
      Begin MSComctlLib.Toolbar tbrMain 
         Height          =   420
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   10785
         _ExtentX        =   19024
         _ExtentY        =   741
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         Appearance      =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   2
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            EndProperty
         EndProperty
         BorderStyle     =   1
      End
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "Remove"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7500
      TabIndex        =   5
      Top             =   3750
      Width           =   765
   End
   Begin VB.CommandButton cmdMoveDown 
      Height          =   345
      Left            =   7620
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":0690
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3180
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdMoveUp 
      Height          =   345
      Left            =   7620
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":0792
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin MSComctlLib.TreeView tvwReport 
      Height          =   6945
      Left            =   3510
      TabIndex        =   2
      Top             =   570
      Width           =   3945
      _ExtentX        =   6959
      _ExtentY        =   12250
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList imlToolbarIcons 
      Left            =   7530
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0894
            Key             =   "imgNew"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":09A6
            Key             =   "imgOpen"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0AB8
            Key             =   "imgSave"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0BCA
            Key             =   "imgProperties"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0CDC
            Key             =   "imgDelete2"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0DEE
            Key             =   "imgDelete"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":0F00
            Key             =   "imgGeneratex"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":1012
            Key             =   "imgObjects"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":1124
            Key             =   "imgGenerate"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView tvwSections 
      Height          =   6945
      Left            =   120
      TabIndex        =   7
      Top             =   660
      Width           =   3315
      _ExtentX        =   5847
      _ExtentY        =   12250
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      Appearance      =   1
   End
   Begin MSComctlLib.TreeView tvwParams 
      Height          =   7185
      Left            =   8310
      TabIndex        =   8
      Top             =   570
      Width           =   4305
      _ExtentX        =   7594
      _ExtentY        =   12674
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList imlReportObject 
      Left            =   7560
      Top             =   5640
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":1236
            Key             =   "imgScroll"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":1348
            Key             =   "imgREX"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":2222
            Key             =   "imgBreak"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":2334
            Key             =   "imgPicture"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":2446
            Key             =   "imgTextz"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":2558
            Key             =   "imgText"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":266A
            Key             =   "imgHeader"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":277C
            Key             =   "imgTemplate"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":288E
            Key             =   "imgData"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":29A0
            Key             =   "imgTableContents"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmReport.frx":2AB2
            Key             =   "imgREXMissing"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblParams 
      BackColor       =   &H80000002&
      Caption         =   "Parameters"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000009&
      Height          =   270
      Left            =   8310
      TabIndex        =   11
      Top             =   300
      Width           =   4275
   End
   Begin VB.Label lblReportTemplate 
      BackColor       =   &H80000002&
      Caption         =   "Report Template"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000009&
      Height          =   270
      Left            =   3510
      TabIndex        =   10
      Top             =   360
      Width           =   3945
   End
   Begin VB.Label lblAvailSections 
      BackColor       =   &H80000002&
      Caption         =   "Available Objects"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000009&
      Height          =   270
      Left            =   120
      TabIndex        =   9
      Top             =   390
      Width           =   3285
   End
   Begin VB.Label lblWarning 
      Alignment       =   2  'Center
      Caption         =   "This module is undergoing development and as such is subject to change without notice."
      Enabled         =   0   'False
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   0
      TabIndex        =   6
      Top             =   390
      Visible         =   0   'False
      Width           =   7590
   End
End
Attribute VB_Name = "frmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const btnREX = "btnREX"
Const REX_Template = "REX Template"

Dim bUseTOC As Boolean
Dim bUseTOF As Boolean
Dim bUseTitlePage As Boolean

Dim bOkToDrag As Boolean
Dim bDragging As Boolean

Dim mfX As Single
Dim mfY As Single
Dim moNode As Node
Dim m_iScrollDir As Integer 'Which way to scroll
Dim mbFlag As Boolean

Dim mMouseDownX As Single
Dim mMouseDownY As Single

Dim sCurrTemplateID As String
Dim sReportTitle As String
Dim sHeadingLogo As String

Dim bChangesMade As Boolean
Dim bInTitle As Boolean

Public stdFuncs As PDSIReport.StdFunctions
Dim brokenTemplate() As String

Private Sub PromoteDecendents(ByRef oParentNode As MSComctlLib.Node, ByRef oTargetNode As MSComctlLib.Node)
  Dim oChildNode As MSComctlLib.Node
  Dim oNode As MSComctlLib.Node
  Dim sChildNode As String
  Dim iOldIndex As Integer
  
  If oParentNode Is Nothing Then
    Exit Sub
  End If
  
  If (oParentNode.Children > 0) Then
    Set oChildNode = oParentNode.Child
    
    Do While (Not oChildNode Is Nothing)
            
      sChildNode = oChildNode.Key
      oChildNode.Key = "*" & oChildNode.Key
      Set oNode = tvwReport.Nodes.Add(oTargetNode.Key, tvwChild, sChildNode, oChildNode.Text, oChildNode.Image)
      iOldIndex = oChildNode.Index
      
      PromoteDecendents oChildNode, oNode
      
      Set oChildNode = oChildNode.Next
      If (iOldIndex <> -1) Then
        tvwReport.Nodes.Remove iOldIndex
        iOldIndex = -1
      End If
    Loop
  End If

End Sub

Private Sub cmdMoveLeft_Click()
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String
Dim oSiblingNode As MSComctlLib.Node
Dim bNodeFound As Boolean
Dim iOldIndex As Integer
Dim sSiblingNode As String
   
   Set oMoveNode = tvwReport.SelectedItem
   Set oPrevNode = oMoveNode.Parent
   
   If Not (oPrevNode Is Nothing) Then
        If (oPrevNode.Key = "DOCROOT") Then Exit Sub
      sMoveNodeKey = oMoveNode.Key
      oMoveNode.Key = "*" & oMoveNode.Key
      sRemoveNodeKey = oMoveNode.Key
   
   If (oPrevNode.Children) > 0 Then
     Set oSiblingNode = oPrevNode.Child
     bNodeFound = False
     iOldIndex = -1
     Do While (Not oSiblingNode Is Nothing)
       If Not bNodeFound And (oSiblingNode = oMoveNode) Then
         bNodeFound = True
       ElseIf bNodeFound Then
         'Move younger sibling to become node children
         sSiblingNode = oSiblingNode.Key
         oSiblingNode.Key = "*" & oSiblingNode.Key
         Set oNode = tvwReport.Nodes.Add(oMoveNode.Key, tvwChild, sSiblingNode, oSiblingNode.Text, oSiblingNode.Image)
         iOldIndex = oSiblingNode.Index
         PromoteDecendents oSiblingNode, oNode
        End If
       Set oSiblingNode = oSiblingNode.Next
       If (iOldIndex <> -1) Then
         tvwReport.Nodes.Remove iOldIndex
         iOldIndex = -1
       End If
     Loop
   End If
   
      
      Set oNode = tvwReport.Nodes.Add(oPrevNode.Key, tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
               End If
            End If
         
         Loop
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
      
      bChangesMade = True
   
   End If

End Sub

Private Sub cmdMoveRight_Click()
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String

   
   Set oMoveNode = tvwReport.SelectedItem
   Set oPrevNode = oMoveNode.Previous
   
   If Not (oPrevNode Is Nothing) Then
      sMoveNodeKey = oMoveNode.Key
      oMoveNode.Key = "*" & oMoveNode.Key
      sRemoveNodeKey = oMoveNode.Key
   
      
      Set oNode = tvwReport.Nodes.Add(oPrevNode.Key, tvwChild, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
               End If
            End If
         
         Loop
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
      
      bChangesMade = True
   
   End If
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
   bOkToDrag = False
   tvwReport.Drag vbEndDrag
   If bDragging Then
      bDragging = False
   End If
End Sub

Private Sub tbrMain_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim sTemplateID As String
Dim bOK As Boolean
Dim oTemplates As frmTemplate

   On Error Resume Next
   
   Select Case Button.Key
      Case "btnNew"
         NewTemplate
         
      Case "btnOpen"
         Set oTemplates = New frmTemplate
         'Load frmTemplate
         oTemplates.iMode = tmOpen
         oTemplates.Show vbModal, Me
         If oTemplates.bOK Then
            sTemplateID = oTemplates.sTemplateID
            bOK = True
         End If
         
         ReleaseObject oTemplates
         DoEvents
         
         If bOK Then
            'reset broken template when load template
            ReDim brokenTemplate(0)
            LoadTemplate sTemplateID
         End If
      
      Case "btnSave"
      If TemplateHasBeenSaved Then
         SaveTemplate
      Else
         SaveTemplateAs
      End If
      
      Case "btnDelete"
         Set oTemplates = New frmTemplate
         'Load frmTemplate
         oTemplates.iMode = tmDelete
         oTemplates.sTemplateID = sCurrTemplateID
         oTemplates.Show vbModal, Me
         
         If oTemplates.bCurrentGone Then
            NewTemplate
         End If
         
         ReleaseObject oTemplates
         DoEvents
         
      'Case "btnChangeReportStyle"
'         ChangeReportStyle
        
      Case "btnGenerate"
        If Not BrokenREXTemplateExists Then
            Load frmRptStyle
            If frmRptStyle.TemplateCount > 1 Then
                frmRptStyle.Show vbModal, Me
            End If
            If frmRptStyle.PrintWordFWR Then
                GenerateReport
            End If
            Unload frmRptStyle
        Else
            MsgBox "Cannot generate report, Missing REX template exists. Please remove missing REX template to proceed", vbCritical, "Error"
        End If
         
      Case "btnObject"
'         If tbrMain.Buttons("btnObject").ButtonMenus.Count > 0 Then
'            'Call tbrMain_ButtonDropDown
'         End If
         
         'MsgBox "Insert Obj"
         'tbrMain.AllowCustomize
         
      Case "btnCreateObject"
         'Create a brand new object
         CreateCustomObject
         
      Case "Delete"
         'ToDo: Add 'Delete' button code.
         MsgBox "Add 'Delete' button code."
      
      Case "Properties"
         'ToDo: Add 'Properties' button code.
         MsgBox "Add 'Properties' button code."
   End Select
   

   ReleaseObject oTemplates

End Sub


Private Function TemplateHasBeenSaved() As Boolean
    TemplateHasBeenSaved = (g_SavedTemplateName <> "")
End Function
Private Function BrokenREXTemplateExists() As Boolean
Dim i As Integer
Dim broken As Boolean
    If UBound(brokenTemplate) = 0 Then
        broken = False
    End If
    For i = 1 To UBound(brokenTemplate)
        If brokenTemplate(i) <> "" Then
            broken = True
            Exit For
        End If
    Next i
    BrokenREXTemplateExists = broken
End Function

Private Sub CancelButton_Click()
   Unload Me
End Sub

Private Sub AddDocument()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String
Dim frmAddDoc As frmFigure

   dtDateTime = Now
   
   sKey = "DOCHDR-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   
   Set frmAddDoc = New frmFigure
   frmAddDoc.OperationMode = InsertFile
   frmAddDoc.Show vbModal, Me
   
   If frmAddDoc.bOK Then
      'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "DOCHDR")
      'AddNode sKey, "DOCHDR"
      'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "DOCHDR")
      stdFuncs.CFiles.Add frmAddDoc.sFileLocation, frmAddDoc.sFileCaption, sKey
      AddNode sKey, "Document: " & frmAddDoc.sFileCaption
   End If
   On Error GoTo 0

   ReleaseObject frmAddDoc
End Sub


Private Sub AddFigure()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String
Dim frmAddFigure As frmFigure

   dtDateTime = Now
   
   sKey = "FIGHDR-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   
   Set frmAddFigure = New frmFigure
   frmAddFigure.OperationMode = InsertFigure
   'Load frmFigure
   frmAddFigure.Show vbModal, Me
   
   If frmAddFigure.bOK Then
      stdFuncs.CFigures.Add frmAddFigure.sFileLocation, frmAddFigure.sFileCaption, sKey
      'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "Figure: " & frmFigure.sFigureCaption)
      'oNode.EnsureVisible
      AddNode sKey, "Figure: " & frmAddFigure.sFileCaption
   End If
   
   ReleaseObject frmAddFigure
   
   On Error GoTo 0
End Sub


Private Sub AddHeading()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String

   dtDateTime = Now
   
   sKey = "HEADER-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   
   Load frmHeading
   frmHeading.txtHeadingCaption.Text = "Heading"
   
   frmHeading.Show vbModal, Me
   
   If frmHeading.bOK Then
      'stdFuncs.CSections.Add frmSection.sSectionName, frmSection.bStartNewPage, frmSection.bOrientationLandscape, sKey
      'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, frmHeading.sHeadingCaption)
      'oNode.EnsureVisible
      AddNode sKey, frmHeading.sHeadingCaption
   End If
   
   ReleaseObject frmHeading
   
   On Error GoTo 0

End Sub

Private Sub AddNode(ByVal sKey As String, ByVal sCaption As String)
Dim oNode As MSComctlLib.Node

   If Not (tvwReport.SelectedItem Is Nothing) Then
      If tvwReport.SelectedItem.Key = "DOCROOT" Then
         Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, sCaption)
      Else
         Set oNode = tvwReport.Nodes.Add(tvwReport.SelectedItem, tvwNext, sKey, sCaption)
         'Set oNode = tvwReport.Nodes.Add(oCurNode, tvwChild, sKey, oItem.Text)
      End If
   Else
      Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, sCaption)
   End If
   
   oNode.EnsureVisible
   oNode.Selected = True
   
   If Left$(sKey, 6) = "BREAK-" Then
      oNode.Image = "imgBreak"
   End If
   If Left$(sKey, 7) = "FIGHDR-" Then
      oNode.Image = "imgPicture"
   End If
   If Left$(sKey, 7) = "DOCHDR-" Then
      oNode.Image = "imgText"
   End If
   If Left$(sKey, 7) = "HEADER-" Then
      oNode.Image = "imgHeader"
   End If
   If Left$(sKey, 4) = "REX-" Then
      oNode.Image = "imgREX"
   End If
End Sub

Private Sub AddREXTemplate()
   On Error Resume Next
   Dim oREX As Object
   Dim objTemplate As Object
   Dim UnitType As Long
   On Error GoTo err_handler
   
   Dim dtDateTime As Date
   dtDateTime = Now
   
   Dim sKey As String
   
   sKey = "REX-"
   
   Dim strRWebConnection As String
   
   strRWebConnection = g_ConnectionString
   
   Me.MousePointer = vbHourglass
   
   'oREX.Init strRWebConnection, strRWebConnection, g_UserID, UnitType, g_HoleID 'sProjectID 'WellID
   
   Set oREX = InstantiateREXObject(strRWebConnection, g_UserID, g_UnitStr, g_HoleID)
     
   Set objTemplate = oREX.OpenTemplateDialog
   
   If objTemplate Is Nothing Then
    'cancel
     GoTo exit_sub
   Else
     sKey = sKey & objTemplate.TemplateID
'     If stdFuncs.CREX.Count = 0 Then
'       AddNode sKey, "REX: " & objTemplate.CustomName
'       stdFuncs.CREX.Add sKey, sKey
'     Else
      Dim sItem As String
      sItem = ""
      
      On Error Resume Next
      sItem = stdFuncs.CREX(sKey)
      On Error GoTo err_handler
      
      If sItem = "" Then
        AddNode sKey, "REX: " & objTemplate.CustomName
        stdFuncs.CREX.Add sKey, sKey
      Else
        MsgBox "Template '" & objTemplate.CustomName & "' already exists. A REX template can only be included once.", vbInformation
      End If
   End If
   
exit_sub:
   ReleaseObject oREX
   Me.MousePointer = vbDefault
   'Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
'   LogError Err.Number, Err.Description, Me.Name & ".CreateHeading"
  MsgBox ("Error: " & Err.number & ", " & Err.Description & ", " & Me.Name)
   Resume exit_sub
End Sub
   
Private Sub AddSectionBreak()
'Dim oItem As MSComctlLib.ListItem
'Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String
Dim oSection As CSection

   On Error GoTo err_handler
   
   dtDateTime = Now
   
   sKey = "BREAK-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   'On Error Resume Next
   
   Load frmSection
   With frmSection.Properties
      'frmSection.txtSectionName.Text = "Section Name"
      .SectionName = "My Section"
      .StartNewPage = True
      .OrientationLandscape = False
      .Unit = 0   'Centimeters
      .MarginTop = 2.5
      .MarginLeft = 2.5
      .MarginBottom = 2.5
      .MarginRight = 1.5
   End With
   frmSection.Initialise
   
   
   frmSection.Show vbModal, Me
   
   If frmSection.bOK Then
      With frmSection.Properties
         Set oSection = stdFuncs.CSections.Add(.SectionName, .StartNewPage, .OrientationLandscape, sKey)
         oSection.Unit = .Unit
         oSection.MarginTop = .MarginTop
         oSection.MarginLeft = .MarginLeft
         oSection.MarginBottom = .MarginBottom
         oSection.MarginRight = .MarginRight
      End With
      'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "{break}")
      'oNode.EnsureVisible
      AddNode sKey, "{break}"
   End If
   
exit_sub:
   ReleaseObject oSection
   ReleaseObject frmSection
   
   Exit Sub
   
err_handler:
   Resume exit_sub

End Sub


Private Sub cmdMoveDown_Click()
'Dim oNode As MSComctlLib.Node
'Dim oNextNode As MSComctlLib.Node
'Dim oMoveNode As MSComctlLib.Node
'
'   Set oMoveNode = tvwReport.SelectedItem
'   Set oNextNode = oMoveNode.Next
'
'   If Not (oNextNode Is Nothing) Then
'      tvwReport.Nodes.Remove tvwReport.SelectedItem.Index
'
'      Set oNode = tvwReport.Nodes.Add(oNextNode, tvwNext, oMoveNode.Key, oMoveNode.Text)
'
'      oNode.Selected = True
'      'tvwReport.SelectedItem = oNode
'   End If
'
Dim oNode As MSComctlLib.Node
Dim oNextNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String

   
   Set oMoveNode = tvwReport.SelectedItem
   Set oNextNode = oMoveNode.Next
   
   If Not (oNextNode Is Nothing) Then
      sMoveNodeKey = oMoveNode.Key
      oMoveNode.Key = "*" & oMoveNode.Key
      sRemoveNodeKey = oMoveNode.Key
      
      Set oNode = tvwReport.Nodes.Add(oNextNode.Key, tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
               End If
            End If
         
         Loop
      
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
   
      bChangesMade = True
      
   End If
End Sub


Private Sub cmdMoveUp_Click()
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String

   
   Set oMoveNode = tvwReport.SelectedItem
   Set oPrevNode = oMoveNode.Previous
   
   If Not (oPrevNode Is Nothing) Then
      sMoveNodeKey = oMoveNode.Key
      oMoveNode.Key = "*" & oMoveNode.Key
      sRemoveNodeKey = oMoveNode.Key
   
   
      
      Set oNode = tvwReport.Nodes.Add(oPrevNode.Key, tvwPrevious, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text, oMoveNode.Image)
               End If
            End If
         
         Loop
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
      
      bChangesMade = True
   
   End If
End Sub
Private Sub FindRemoveBrokenREXTemplate(brokenTemplateID As String)
'scan broken rex template list and remove it
Dim i As Integer
If UBound(brokenTemplate) = 0 Then Exit Sub
For i = 1 To UBound(brokenTemplate)
    If brokenTemplate(i) = brokenTemplateID Then
        brokenTemplate(i) = ""
    End If
Next i
End Sub
Private Sub cmdRemove_Click()
Dim sKey As String
Dim bNeedWireline As Boolean
Dim bNeedSidewall As Boolean
Dim bNeedWLPressure As Boolean
Dim bNeedRotarySidewall As Boolean
Dim bNeedCore As Boolean
Dim bNeedDGR As Boolean
Dim bNeedLWD As Boolean
Dim oNode As MSComctlLib.Node
Dim colNodes As Collection
Dim bRemoved As Boolean
Dim sTempKey As String

   bRemoved = False

   If Not (tvwReport.SelectedItem Is Nothing) Then
      If Not (tvwReport.SelectedItem.Key = "DOCROOT") Then
         If tvwReport.SelectedItem.Children = 0 Then
            sKey = tvwReport.SelectedItem.Key
            tvwReport.Nodes.Remove sKey
            FindRemoveBrokenREXTemplate (sKey)
            bRemoved = True
            
            On Error Resume Next
            
            sTempKey = sKey
            If Left$(sTempKey, 7) = "HEADER-" Then
               sTempKey = Mid$(sTempKey, 8)
               If InStr(1, sTempKey, "-") <> 0 Then
                  sTempKey = Left$(sTempKey, InStr(1, sTempKey, "-") - 1)
               End If
               If sTempKey = "DIS" Then sTempKey = "DISC"
               If sTempKey = "COR" Then sTempKey = "CORE"
               If sTempKey = "WSP" Then sTempKey = "WLSPL"
               If sTempKey = "RSW" Then sTempKey = "RSWC"
               If sTempKey = "UNT" Then sTempKey = "UNIT"
               If sTempKey = "WEL" Then sTempKey = "WELL"
               If sTempKey = "LES" Then sTempKey = "LESN"
               If sTempKey = "SUM" Then sTempKey = "SUM"
               
               sTempKey = "HDR_" & sTempKey
            End If
            tvwSections.Nodes(sTempKey).ForeColor = vbWindowText
            
            'Try and remove from all collections
            stdFuncs.CReportObjects.Remove sKey
            stdFuncs.CFigures.Remove sKey
            stdFuncs.CSections.Remove sKey
            stdFuncs.CTexts.Remove sKey
            stdFuncs.CFiles.Remove sKey
            stdFuncs.CREX.Remove sKey
            
            bChangesMade = True
         End If
      End If
   End If
            
   If Not bRemoved Then
      GoTo exit_sub
   End If
   
   bNeedWireline = False
   bNeedSidewall = False
   bNeedWLPressure = False
   bNeedRotarySidewall = False
   bNeedCore = False
   bNeedDGR = False
   bNeedLWD = False
   
   'Check needed Params
   Set colNodes = New Collection
   
   Set oNode = Me.tvwReport.Nodes("DOCROOT")
   
   Do While (Not oNode Is Nothing)
      
      If Not (oNode.Child Is Nothing) Then
         colNodes.Add oNode.Key
         Set oNode = oNode.Child
      ElseIf Not (oNode.Next Is Nothing) Then
         Set oNode = oNode.Next
      Else
         If colNodes.Count > 0 Then
            Do While colNodes.Count > 0
               'If colNodes.Count > 0 Then
                  Set oNode = Me.tvwReport.Nodes(colNodes(colNodes.Count))
                  colNodes.Remove colNodes.Count
                  If Not (oNode.Next Is Nothing) Then
                     Set oNode = oNode.Next
                     Exit Do
                  Else
                     Set oNode = Nothing
                  End If
               'Else
               '   Set oNode = Nothing
               'End If
            Loop
         Else
            Set oNode = Nothing
         End If
      End If
      
      'iLevel = colNodes.Count
      If Not (oNode Is Nothing) Then
         If Left$(oNode.Key, 10) = "HEADER-WLP" Or Left$(oNode.Key, 4) = "WLP_" Then
            bNeedWLPressure = True
         ElseIf Left$(oNode.Key, 12) = "HEADER-WLSPL" Or Left$(oNode.Key, 6) = "WLSPL_" Then
            bNeedWLPressure = True
         ElseIf Left$(oNode.Key, 10) = "HEADER-SWC" Or Left$(oNode.Key, 4) = "SWC_" Then
            bNeedSidewall = True
         ElseIf Left$(oNode.Key, 9) = "HEADER-WL" Or Left$(oNode.Key, 3) = "WL_" Then
            bNeedWireline = True
         ElseIf Left$(oNode.Key, 11) = "HEADER-RSWC" Or Left$(oNode.Key, 5) = "RSWC_" Then
            bNeedRotarySidewall = True
         ElseIf Left$(oNode.Key, 11) = "HEADER-CORE" Or Left$(oNode.Key, 5) = "CORE_" Then
            bNeedCore = True
         ElseIf Left$(oNode.Key, 10) = "HEADER-DGR" Or Left$(oNode.Key, 4) = "DGR_" Then
            bNeedDGR = True
         ElseIf Left$(oNode.Key, 10) = "HEADER-LWD" Or Left$(oNode.Key, 4) = "LWD_" Then
            If oNode.Key <> "LWD_Summary" Then
               bNeedLWD = True
            End If
         End If
      End If
      
   Loop
   
   

   'Remove unneeded Params
   If Not bNeedWireline Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Wireline")
      On Error GoTo err_handler
      
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedSidewall Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Sidewall Core")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedWLPressure Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Wireline Pressure")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedRotarySidewall Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Rotary Sidewall Core")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedCore Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Coring")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedDGR Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("Morning Report")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   If Not bNeedLWD Then
      ReleaseObject oNode
      On Error Resume Next
      Set oNode = tvwParams.Nodes("LWD")
      On Error GoTo err_handler
         
      If Not (oNode Is Nothing) Then
         tvwParams.Nodes.Remove oNode.Index
      End If
   End If
   
   On Error GoTo err_handler
   
exit_sub:
   ReleaseObject oNode
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Sub SaveTemplateAs()
Dim oTempProp As frmTemplatePropeties

   'Load frmTemplatePropeties
   Set oTempProp = New frmTemplatePropeties
   With oTempProp
      .OperationMode = tpmSaveAs
      .TemplateName = tvwReport.Nodes("DOCROOT").Text
      '.txtTemplateName.Text = .TemplateName
      .ReportTitle = sReportTitle
      .HeadingLogo = sHeadingLogo
      '.txtReportTitle.Text = .ReportTitle
      
      .Show vbModal, Me
      
      If .ReturnOK Then
         tvwReport.Nodes("DOCROOT").Text = .TemplateName
         sReportTitle = .ReportTitle
         
         sCurrTemplateID = "" 'Force to save new
         
         SaveTemplate
      End If
   End With
   
   ReleaseObject oTempProp
   
End Sub


Sub SaveTemplate()
Dim sSQL As String
Dim sTemplateID As String
Dim sSectionID As String
Dim sFigureID As String
Dim sTextID As String

Dim oNode As MSComctlLib.Node
Dim iLevel As Long
Dim colNodes As Collection
Dim lSequence As Long
Dim sObjectID As String
Dim sLayerID As String
Dim sComponentID As String
Dim sRptObjType As String
Dim iLayer As Long
Dim iComponent As Long
Dim oLayer As PDSIReport.CLayer
Dim oComponent As PDSIReport.CComponent

   Screen.MousePointer = vbHourglass
   
   lSequence = 0
   
   Set colNodes = New Collection

   If sCurrTemplateID <> "" Then
      If InStr(1, UCase(g_Conn.ConnectionString), "JET.OLEDB") = 0 Then
         NavDeleteForeignKey "RPT_Template", sCurrTemplateID, 0, False, True
      Else
         RWEB_Open
         g_Conn.Execute "DELETE FROM RPT_Template WHERE TemplateID=" & SqlChar(sCurrTemplateID)
         RWEB_Close
      End If
   End If
   
   RWEB_Open
   'g_Conn.Execute "DELETE FROM RPT_Template"
   
   sTemplateID = CreateGUID
   sCurrTemplateID = sTemplateID
   
   sSQL = "INSERT INTO RPT_Template (TemplateID,TemplateName,ReportTitle,HeadingLogo) "
   sSQL = sSQL & " VALUES ("
   sSQL = sSQL & SqlGUID(sTemplateID)
   sSQL = sSQL & "," & SqlChar(Me.tvwReport.Nodes("DOCROOT").Text)
   sSQL = sSQL & "," & SqlChar(sReportTitle)
   sSQL = sSQL & "," & SqlChar(sHeadingLogo)
   sSQL = sSQL & ")"
   g_Conn.Execute sSQL
   
   'CreateHeading oNode.Text, iLevel
   sObjectID = CreateGUID
   sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
   sSQL = sSQL & " VALUES ("
   sSQL = sSQL & SqlGUID(sObjectID)
   sSQL = sSQL & "," & SqlGUID(sTemplateID)
   sSQL = sSQL & "," & SqlChar(stdFuncs.CSections("DOCMARGIN").SectionName)
   sSQL = sSQL & "," & SqlChar("DOCMARGIN")
   sSQL = sSQL & "," & iLevel       'Level
   sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
   sSQL = sSQL & ")"
   g_Conn.Execute sSQL

   sSectionID = CreateGUID
   sSQL = "INSERT INTO RPT_Section (SectionID,ObjectID,StartNewPage,OrientationLandscape, "
   sSQL = sSQL & " Unit,MarginTop,MarginLeft,MarginBottom,MarginRight) "
   sSQL = sSQL & " VALUES ("
   sSQL = sSQL & SqlGUID(sSectionID)
   sSQL = sSQL & "," & SqlGUID(sObjectID)
   If stdFuncs.CSections("DOCMARGIN").StartNewPage = True Then
      sSQL = sSQL & ",1"
   Else
      sSQL = sSQL & ",0"
   End If
   If stdFuncs.CSections("DOCMARGIN").OrientationLandscape = True Then
      sSQL = sSQL & ",1"
   Else
      sSQL = sSQL & ",0"
   End If
   sSQL = sSQL & "," & stdFuncs.CSections("DOCMARGIN").Unit
   sSQL = sSQL & "," & stdFuncs.CSections("DOCMARGIN").MarginTop
   sSQL = sSQL & "," & stdFuncs.CSections("DOCMARGIN").MarginLeft
   sSQL = sSQL & "," & stdFuncs.CSections("DOCMARGIN").MarginBottom
   sSQL = sSQL & "," & stdFuncs.CSections("DOCMARGIN").MarginRight
   sSQL = sSQL & ")"
   g_Conn.Execute sSQL
   
      Set oNode = Me.tvwReport.Nodes("DOCROOT")
      
      
      Do While (Not oNode Is Nothing)
'         prgReport.Value = oNode.Index
         
         'Debug.Print oNode.Text
         
         If Not (oNode.Child Is Nothing) Then
            colNodes.Add oNode.Key
            Set oNode = oNode.Child
         ElseIf Not (oNode.Next Is Nothing) Then
            Set oNode = oNode.Next
         Else
           If colNodes.Count > 0 Then
            Do While colNodes.Count > 0
               'If colNodes.Count > 0 Then
                  Set oNode = Me.tvwReport.Nodes(colNodes(colNodes.Count))
                  colNodes.Remove colNodes.Count
                  If Not (oNode.Next Is Nothing) Then
                     Set oNode = oNode.Next
                     Exit Do
                  Else
                     Set oNode = Nothing
                  End If
               'Else
               '   Set oNode = Nothing
               'End If
            Loop
           Else
            Set oNode = Nothing
           End If
         End If
         
         iLevel = colNodes.Count
         
         If Not (oNode Is Nothing) Then
            
            lSequence = lSequence + 1
            
            'prgReport.Value = oNode.Index + 7
            'ShowProgress oNode.Index + 7, oNode.Text
            'DoEvents
            
            sRptObjType = ""
            
            Select Case oNode.Key
               Case "Title":                             'TitlePage
                  sObjectID = CreateGUID
                  sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                  sSQL = sSQL & " VALUES ("
                  sSQL = sSQL & SqlGUID(sObjectID)
                  sSQL = sSQL & "," & SqlGUID(sTemplateID)
                  sSQL = sSQL & "," & SqlChar("")
                  sSQL = sSQL & "," & SqlChar("TITLE")
                  sSQL = sSQL & "," & iLevel       'Level
                  sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                  sSQL = sSQL & ")"
                  g_Conn.Execute sSQL
                  
               Case "Table_Of_Contents":                 'TableOfContents iLevel
                  sObjectID = CreateGUID
                  sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                  sSQL = sSQL & " VALUES ("
                  sSQL = sSQL & SqlGUID(sObjectID)
                  sSQL = sSQL & "," & SqlGUID(sTemplateID)
                  sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                  sSQL = sSQL & "," & SqlChar("TOC")
                  sSQL = sSQL & "," & iLevel       'Level
                  sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                  sSQL = sSQL & ")"
                  g_Conn.Execute sSQL
                  
               Case "Table_Of_Figures":                  'TableOfFigures iLevel
                  sObjectID = CreateGUID
                  sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                  sSQL = sSQL & " VALUES ("
                  sSQL = sSQL & SqlGUID(sObjectID)
                  sSQL = sSQL & "," & SqlGUID(sTemplateID)
                  sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                  sSQL = sSQL & "," & SqlChar("TOF")
                  sSQL = sSQL & "," & iLevel       'Level
                  sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                  sSQL = sSQL & ")"
                  g_Conn.Execute sSQL
                  
               Case "Location_Details":                  'LocationDetails vbdoc, iLevel
                  sRptObjType = "LOC_DETAIL"
                  
               Case "Participating_Interests":           'ParticipatingInterests vbdoc, iLevel
                  sRptObjType = "PART_INT"
                  
               Case "Primary_Dates":                     'PrimaryDates vbdoc, iLevel
                  sRptObjType = "PRIM_DATE"
               
               Case "Well_Section_Dates":                'WellSectionDates vbdoc, iLevel
                  sRptObjType = "WELSEC_DTE"
                  
               Case "Well_Status":                       'WellStatus vbdoc, iLevel
                  sRptObjType = "WELL_STAT"
                  
               Case "Casing_Summary":                    'CasingSummary vbdoc, iLevel
                  sRptObjType = "CASING_SUM"
                  
               Case "Hole_Summary":                      'HoleSummary vbdoc, iLevel
                  sRptObjType = "HOLE_SUM"
                  
               Case "Well_Completion_Details":           'WellCompletionDetails vbdoc, iLevel
                  sRptObjType = "WELL_COMP"
                  
               Case "Formation_Tops":                    'FormationTops vbdoc, iLevel
                  sRptObjType = "FORM_TOPS"
                  
               Case "Wireline_Logging_Temperature_Summary": 'WirelineLogging_TemperatureSummary vbdoc, iLevel
                  sRptObjType = "LOG_SUM"
               
               Case "Wireline_Pressure_Summary":         'WirelinePressureSummary vbdoc, iLevel
               Case "Sidewall_Core_Shot_Summary":        'SidewallCoreShotSummary vbdoc, iLevel
                  sRptObjType = "SWC_SUM"
                  
               Case "Sidewall_Core_Recovery_Tabular_Summary": 'SidewallCoreRecoveryTabularSummary vbdoc, iLevel
                  sRptObjType = "SWC_TBSUM"
               
               Case "Rotary_Coring_Summary":             'RotaryCoringSummary vbdoc, iLevel
                  sRptObjType = "RSWC_SUM"
               
               Case "Rotary_Core_Recovery_Tabular_Summary": 'RotaryCoreRecoveryTabularSummary vbdoc, iLevel
                  sRptObjType = "RSWC_TBSUM"
               
               Case "LWD_Summary":                       'LWDSummary vbdoc, iLevel
                  sRptObjType = "LWD_SUM"
                  
               Case "Coring_Summary":                    'CoringSummary vbdoc, iLevel
                  sRptObjType = "CORE_SUM"
               
               Case "Geological_Summary":                'GeologicalSummary vbdoc, iLevel
                  sObjectID = CreateGUID
                  sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                  sSQL = sSQL & " VALUES ("
                  sSQL = sSQL & SqlGUID(sObjectID)
                  sSQL = sSQL & "," & SqlGUID(sTemplateID)
                  sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                  sSQL = sSQL & "," & SqlChar("GEO_SUM")
                  sSQL = sSQL & "," & iLevel       'Level
                  sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                  sSQL = sSQL & ")"
                  g_Conn.Execute sSQL
               
               Case "Drilling_Summary":                  'DrillingSummary vbdoc, iLevel
                  sObjectID = CreateGUID
                  sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                  sSQL = sSQL & " VALUES ("
                  sSQL = sSQL & SqlGUID(sObjectID)
                  sSQL = sSQL & "," & SqlGUID(sTemplateID)
                  sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                  sSQL = sSQL & "," & SqlChar("DRILL_SUM")
                  sSQL = sSQL & "," & iLevel       'Level
                  sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                  sSQL = sSQL & ")"
                  g_Conn.Execute sSQL
               
               Case "Cuttings_Descriptions":
                  sRptObjType = "CUT_DESC"
                  SaveReportObject sTemplateID, oNode.Key, sRptObjType, iLevel, lSequence
               
               Case Else
                  If oNode.Key = "DOCROOT" Then
                  
                  'Wireline Objects
                  ElseIf Left$(oNode.Key, 3) = "WL_" Then
                     Select Case oNode.Key
                        Case "WL_WellData":        sRptObjType = "WL_WELLDAT"
                        Case "WL_SuiteData":       sRptObjType = "WL_SUITDAT"
                        Case "WL_HoleData":        sRptObjType = "WL_HOLEDAT"
                        Case "WL_Operations":      sRptObjType = "WL_OPS"
                        Case "WL_Casing":          sRptObjType = "WL_CASING"
                        Case "WL_WaterBaseMud":    sRptObjType = "WL_H2OMUD"
                        Case "WL_OilBaseMud":      sRptObjType = "WL_OILMUD"
                        Case "WL_Temp":            sRptObjType = "WL_TEMP"
                        Case "WL_RunSummary":      sRptObjType = "WL_RUNSUM"
                        Case "WL_Horner":
                            'insert figures
                            sSQL = ""
                            sObjectID = CreateGUID
                            sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                            sSQL = sSQL & " VALUES ("
                            sSQL = sSQL & SqlGUID(sObjectID)
                            sSQL = sSQL & "," & SqlGUID(sTemplateID)
                            sSQL = sSQL & "," & SqlChar("")
                            sSQL = sSQL & "," & SqlChar(Left(UCase(oNode.Key), 10))
                            sSQL = sSQL & "," & iLevel       'Level
                            sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                            sSQL = sSQL & ")"
                            g_Conn.Execute sSQL
                     
                            sFigureID = CreateGUID
                            sSQL = "INSERT INTO RPT_Figure (FigureID,ObjectID,Caption,FileName) "
                            sSQL = sSQL & " VALUES ("
                            sSQL = sSQL & SqlGUID(sFigureID)
                            sSQL = sSQL & "," & SqlGUID(sObjectID)
                            sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).Caption)
                            sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).FileName)
                            sSQL = sSQL & ")"
                            g_Conn.Execute sSQL
                     
                     End Select
                     
                  'Sidewall Core Objects
                  ElseIf Left$(oNode.Key, 4) = "SWC_" Then
                     Select Case oNode.Key
                        Case "SWC_ShotHeader":     sRptObjType = "SWC_HEAD"
                        Case "SWC_ShotTotals":     sRptObjType = "SWC_TOTL"
                        Case "SWC_Shots":          sRptObjType = "SWC_SHOTS"
                        Case "SWC_Remarks":        sRptObjType = "SWC_REM"
                        Case "SWC_Descriptions":   sRptObjType = "SWC_DESC"
                     End Select
                  
                  'Wireline Pressure Objects
                  ElseIf Left$(oNode.Key, 4) = "WLP_" Then
                     Select Case oNode.Key
                        Case "WLP_RunData":        sRptObjType = "WLP_RUN"
                        Case "WLP_ToolData":       sRptObjType = "WLP_TOOL"
                        Case "WLP_PressureData":   sRptObjType = "WLP_PRESS"
                     End Select
                  
                  'Wireline Pressure Sampling Objects
                  ElseIf Left$(oNode.Key, 6) = "WLSPL_" Then
                     Select Case oNode.Key
                        Case "WLSPL_PreTest":      sRptObjType = "WLSPL_PRE"
                        Case "WLSPL_Sampling":     sRptObjType = "WLSPL_SAMP"
                        Case "WLSPL_Chamber":      sRptObjType = "WLSPL_CHAM"
                        Case "WLSPL_GasSample":    sRptObjType = "WLSPL_GAS"
                        Case "WLSPL_HCSample":     sRptObjType = "WLSPL_HC"
                        Case "WLSPL_FluidSample":  sRptObjType = "WLSPL_FLU"
                     End Select
                  
                  'Rotary Sidewall Core Objects
                  ElseIf Left$(oNode.Key, 5) = "RSWC_" Then
                     Select Case oNode.Key
                        Case "RSWC_Data":             sRptObjType = "RSWC_DATA"
                        Case "RSWC_Descriptions":     sRptObjType = "RSWC_DESC"
                     End Select
                  
                  'Coring Objects
                  ElseIf Left$(oNode.Key, 5) = "CORE_" Then
                     Select Case oNode.Key
                        Case "CORE_Header":           sRptObjType = "CORE_HEAD"
                        Case "CORE_Descriptions":     sRptObjType = "CORE_DESC"
                     End Select
                  
                  'Well Objects
                  ElseIf Left$(oNode.Key, 5) = "WELL_" Then
                     Select Case oNode.Key
                        Case "WELL_Diary":               sRptObjType = "WELL_DIARY"
                        Case "WELL_Operations":          sRptObjType = "WELL_OPS"
                        Case "WELL_GasSummary":          sRptObjType = "WELL_GAS"
                        Case "WELL_Intervals":           sRptObjType = "WELL_INT"
                        Case "WELL_HydrocarbonShows":    sRptObjType = "WELL_SHOW"
                        Case "WELL_MudWater":            sRptObjType = "WELL_MUDW"
                        Case "WELL_MudOil":              sRptObjType = "WELL_MUDO"
                        Case "WELL_BitRecord":           sRptObjType = "WELL_BIT"
                        Case "WELL_BitRecordRange":      sRptObjType = "WELL_BITRN"
                        Case "WELL_BottomHoleLocation":  sRptObjType = "WELL_BLOCN"
                        Case "WELL_Sketch", "WELL_TimeVsDepth":
                            'insert figures
                            sSQL = ""
                            sObjectID = CreateGUID
                            sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                            sSQL = sSQL & " VALUES ("
                            sSQL = sSQL & SqlGUID(sObjectID)
                            sSQL = sSQL & "," & SqlGUID(sTemplateID)
                            sSQL = sSQL & "," & SqlChar("")
                            sSQL = sSQL & "," & SqlChar(Left(UCase(oNode.Key), 10))
                            sSQL = sSQL & "," & iLevel       'Level
                            sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                            sSQL = sSQL & ")"
                            g_Conn.Execute sSQL
                     
                            sFigureID = CreateGUID
                            sSQL = "INSERT INTO RPT_Figure (FigureID,ObjectID,Caption,FileName) "
                            sSQL = sSQL & " VALUES ("
                            sSQL = sSQL & SqlGUID(sFigureID)
                            sSQL = sSQL & "," & SqlGUID(sObjectID)
                            sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).Caption)
                            sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).FileName)
                            sSQL = sSQL & ")"
                            g_Conn.Execute sSQL
                     End Select
                  
                  'DGR Objects
                  ElseIf Left$(oNode.Key, 4) = "DGR_" Then
                     Select Case oNode.Key
                        Case "DGR_Header":            sRptObjType = "DGR_HEAD"
                        Case "DGR_Operations":        sRptObjType = "DGR_OPS"
                        Case "DGR_H24Plan":           sRptObjType = "DGR_24PLAN"
                        Case "DGR_CurrentOps":        sRptObjType = "DGR_COPS"
                        Case "DGR_Lithology":         sRptObjType = "DGR_LITH"
                        Case "DGR_Fluorescence":      sRptObjType = "DGR_FLUORO"
                        Case "DGR_Formation":         sRptObjType = "DGR_FORM"
                        Case "DGR_Sample":            sRptObjType = "DGR_SAMPLE"
                        Case "DGR_MudLog":            sRptObjType = "DGR_MUDLOG"
                        Case "DGR_MWD":               sRptObjType = "DGR_MWD"
                        Case "DGR_Wireline":          sRptObjType = "DGR_WLINE"
                        Case "DGR_Remarks":           sRptObjType = "DGR_REMARK"
                        Case "DGR_GasSummary":        sRptObjType = "DGR_GAS"
                        Case "DGR_GasSummaryRanged":  sRptObjType = "DGR_GASRNG"
                        Case "DGR_Calcimetry":        sRptObjType = "DGR_CALC"
                        Case "DGR_CalcSummary":       sRptObjType = "DGR_CALCSM"
                        Case "DGR_Geologists":        sRptObjType = "DGR_GEO"
                     End Select
                     
                  'Unit of Measure Objects
                  ElseIf Left$(oNode.Key, 5) = "UNIT_" Then
                     Select Case oNode.Key
                        Case "UNIT_Category":         sRptObjType = "UNIT_CAT"
                        Case "UNIT_Selected":         sRptObjType = "UNIT_SEL"
                     End Select
                     
                  'LWD Objects
                  ElseIf Left$(oNode.Key, 4) = "LWD_" Then
                     Select Case oNode.Key
                        Case "LWD_RunData":           sRptObjType = "LWD_RUN"
                        Case "LWD_Hole":              sRptObjType = "LWD_HOLE"
                        Case "LWD_Drilling":          sRptObjType = "LWD_DRILL"
                        Case "LWD_Bit":               sRptObjType = "LWD_BIT"
                        Case "LWD_MudWater":          sRptObjType = "LWD_MUDW"
                        Case "LWD_MudOil":            sRptObjType = "LWD_MUDO"
                        Case "LWD_Telemetry":         sRptObjType = "LWD_TEL"
                        Case "LWD_TelemetryBattery":  sRptObjType = "LWD_TELBAT"
                        Case "LWD_Tool":              sRptObjType = "LWD_TOOL"
                        Case "LWD_Acquisition":       sRptObjType = "LWD_ACQ"
                        Case "LWD_Operations":        sRptObjType = "LWD_OPS"
                        Case "LWD_TimeAnalysis":      sRptObjType = "LWD_TIME"
                     End Select
                     
                  'Lessons Objects
                  ElseIf Left$(oNode.Key, 5) = "LESN_" Then
                     Select Case oNode.Key
                        Case "LESN_Formation":        sRptObjType = "LESN_FORM"
                        Case "LESN_Category":         sRptObjType = "LESN_CAT"
                     End Select
                  
                  'Formation Tops Objects
                  ElseIf Left$(oNode.Key, 4) = "TOP_" Then
                     Select Case oNode.Key
                        Case "TOP_Header":            sRptObjType = "TOPS_HEAD"
                        Case "TOP_Formations":        sRptObjType = "TOPS_FORM"
                     End Select
                  
                  ElseIf Left$(oNode.Key, 6) = "BREAK-" Then
                     'CreateHeading oNode.Text, iLevel
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CSections(oNode.Key).SectionName)
                     sSQL = sSQL & "," & SqlChar("BREAK")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  
                     sSectionID = CreateGUID
                     sSQL = "INSERT INTO RPT_Section (SectionID,ObjectID,StartNewPage,OrientationLandscape, "
                     sSQL = sSQL & " Unit,MarginTop,MarginLeft,MarginBottom,MarginRight) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sSectionID)
                     sSQL = sSQL & "," & SqlGUID(sObjectID)
                     If stdFuncs.CSections(oNode.Key).StartNewPage = True Then
                        sSQL = sSQL & ",1"
                     Else
                        sSQL = sSQL & ",0"
                     End If
                     If stdFuncs.CSections(oNode.Key).OrientationLandscape = True Then
                        sSQL = sSQL & ",1"
                     Else
                        sSQL = sSQL & ",0"
                     End If
                     sSQL = sSQL & "," & stdFuncs.CSections(oNode.Key).Unit
                     sSQL = sSQL & "," & stdFuncs.CSections(oNode.Key).MarginTop
                     sSQL = sSQL & "," & stdFuncs.CSections(oNode.Key).MarginLeft
                     sSQL = sSQL & "," & stdFuncs.CSections(oNode.Key).MarginBottom
                     sSQL = sSQL & "," & stdFuncs.CSections(oNode.Key).MarginRight
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  
                  ElseIf Left$(oNode.Key, 7) = "DOCHDR-" Then
                     'CreateHeading oNode.Text, iLevel
                     'InsertDocument "D:\BFR2003.pdf"
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar("")
                     sSQL = sSQL & "," & SqlChar("DOCHDR")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                     sFigureID = CreateGUID
                     sSQL = "INSERT INTO RPT_Figure (FigureID,ObjectID,Caption,FileName) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sFigureID)
                     sSQL = sSQL & "," & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CFiles(oNode.Key).Caption)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CFiles(oNode.Key).FileName)
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                  ElseIf Left$(oNode.Key, 7) = "HEADER-" Then
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     If Left$(oNode.Key, 12) = "HEADER-WLSPL" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-WSP")
                     ElseIf Left$(oNode.Key, 10) = "HEADER-WLP" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-WLP")
                     ElseIf Left$(oNode.Key, 9) = "HEADER-WL" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-WL")
                     ElseIf Left$(oNode.Key, 10) = "HEADER-SWC" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-SWC")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-RSWC" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-RSW")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-CORE" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-COR")
                     ElseIf Left$(oNode.Key, 10) = "HEADER-DGR" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-DGR")
                     ElseIf Left$(oNode.Key, 10) = "HEADER-LWD" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-LWD")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-DISC" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-DIS")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-UNIT" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-UNT")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-WELL" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-WEL")
                     ElseIf Left$(oNode.Key, 10) = "HEADER-SUM" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-SUM")
                     ElseIf Left$(oNode.Key, 11) = "HEADER-LESN" Then
                        sSQL = sSQL & "," & SqlChar("HEADER-LES")
                     Else
                        sSQL = sSQL & "," & SqlChar("HEADER")
                     End If
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                  ElseIf Left$(oNode.Key, 7) = "FIGHDR-" Then
                     'Set stdFuncs = frmReport.stdFuncs
                     'CreateHeading oNode.Text, iLevel
                     'InsertFigure stdFuncs.CFigures(oNode.Key).FileName, stdFuncs.CFigures(oNode.Key).Caption
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar("")
                     sSQL = sSQL & "," & SqlChar("FIGHDR")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                     sFigureID = CreateGUID
                     sSQL = "INSERT INTO RPT_Figure (FigureID,ObjectID,Caption,FileName) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sFigureID)
                     sSQL = sSQL & "," & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).Caption)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CFigures(oNode.Key).FileName)
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf oNode.Key = "Operator" Then
                     'sRptObjType = "OPERATOR"
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     sSQL = sSQL & "," & SqlChar("OPERATOR") 'sRptObjType)
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf oNode.Key = "ReportTitle" Then
                     'sRptObjType = "REP_TITLE"
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     sSQL = sSQL & "," & SqlChar("REP_TITLE") 'sRptObjType)
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf oNode.Key = "WellName" Then
                     'sRptObjType = "WELL_NAME"
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     sSQL = sSQL & "," & SqlChar("WELL_NAME") 'sRptObjType)
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf Left$(oNode.Key, 8) = "TEXTHDR-" Then
                     'Set stdFuncs = frmReport.stdFuncs
                     'CreateHeading oNode.Text, iLevel
                     'InsertFigure stdFuncs.CFigures(oNode.Key).FileName, stdFuncs.CFigures(oNode.Key).Caption
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     sSQL = sSQL & "," & SqlChar("TEXTHDR")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                     sTextID = CreateGUID
                     sSQL = "INSERT INTO RPT_Text (TextID,ObjectID,Caption,ReportText) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sTextID)
                     sSQL = sSQL & "," & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CTexts(oNode.Key).TextLabel)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CTexts(oNode.Key).ReportText)
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf Left$(oNode.Key, 12) = "WLSPL_Header" Then
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(tvwReport.Nodes(oNode.Key).Text)
                     sSQL = sSQL & "," & SqlChar("TEXTHDR")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                     
                     sTextID = CreateGUID
                     sSQL = "INSERT INTO RPT_Text (TextID,ObjectID,Caption,ReportText) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sTextID)
                     sSQL = sSQL & "," & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CTexts(oNode.Key).TextLabel)
                     sSQL = sSQL & "," & SqlChar(stdFuncs.CTexts(oNode.Key).ReportText)
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf Left$(oNode.Key, 5) = "DISC_" Then
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(oNode.Key)
                     sSQL = sSQL & "," & SqlChar("DISC_ITEM")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  ElseIf Left$(oNode.Key, 4) = "REX-" Then
                     sObjectID = CreateGUID
                     sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq) "
                     sSQL = sSQL & " VALUES ("
                     sSQL = sSQL & SqlGUID(sObjectID)
                     sSQL = sSQL & "," & SqlGUID(sTemplateID)
                     sSQL = sSQL & "," & SqlChar(oNode.Key)
                     sSQL = sSQL & "," & SqlChar("REX_ITEM")
                     sSQL = sSQL & "," & iLevel       'Level
                     sSQL = sSQL & "," & lSequence 'oNode.Index  'Seq
                     sSQL = sSQL & ")"
                     g_Conn.Execute sSQL
                  Else
                     MsgBox oNode.Key
                  End If
            End Select
            
            If sRptObjType <> "" Then
               SaveReportObject sTemplateID, oNode.Key, sRptObjType, iLevel, lSequence
            End If
            
            'If oNode.Key <> "Title" And oNode.Key <> "Table_Of_Contents" Then
            '   Set vbSection = vbdoc.Sections(vbdoc.Sections.Count)
            '   InsertEndOfSection vbSection, vbCrLf
            'End If
         
            'If Not (vbTOC Is Nothing) Then
            '   vbTOC.Update
            'End If
         
         End If
      
      Loop
   
   
   RWEB_Close
   Screen.MousePointer = vbDefault
   
End Sub


Private Sub Form_Load()
Dim objButton As MSComctlLib.Button
Dim oListItem As ListItem
Dim oButtonMenu As MSComctlLib.ButtonMenu
Dim oNode As MSComctlLib.Node
Dim oRS As ADODB.Recordset
Dim sSQL As String

   On Error GoTo err_handler
   
   sCurrTemplateID = ""
   
   tvwReport.ImageList = imlReportObject
   
   With lblAvailSections
      .BackColor = vbButtonFace '3DFace 'vbHighlight
      .ForeColor = vbButtonText   'vbHighlightText
      .FontName = Me.FontName '"Tahoma"
      .FontSize = Me.FontSize
      .FontBold = Me.FontBold 'False
      .AutoSize = True
      .AutoSize = False
   End With
   
   With lblReportTemplate
      .BackColor = vbButtonFace '3DFace 'vbHighlight
      .ForeColor = vbButtonText   'vbHighlightText
      .FontName = Me.FontName '"Tahoma"
      .FontSize = Me.FontSize
      .FontBold = Me.FontBold 'False
      .AutoSize = True
      .AutoSize = False
   End With
   
   With lblParams
      .BackColor = vbButtonFace '3DFace 'vbHighlight
      .ForeColor = vbButtonText   'vbHighlightText
      .FontName = Me.FontName '"Tahoma"
      .FontSize = Me.FontSize
      .FontBold = Me.FontBold 'False
      .AutoSize = True
      .AutoSize = False
   End With
   
   With tbrMain
      .Buttons.Clear
      .Appearance = ccFlat 'cc3D 'Flat
      .BorderStyle = ccNone
      .style = tbrFlat
      .AllowCustomize = False 'True
      .ImageList = imlToolbarIcons
      '.DisabledImageList = imlMainDisabled
      '.ShowTips = True
      .TextAlignment = tbrTextAlignBottom 'tbrTextAlignRight
      
   End With
    
   With CoolBar1
      .BandBorders = True
      .Bands(1).style = cc3BandNormal 'cc3BandFixedSize
      .VariantHeight = False
      '.min
   End With
   

   With tbrMain.Buttons
      .Clear
      
      Set objButton = .Add(, "btnNew", "", tbrDefault, "imgNew")
      objButton.ToolTipText = "New Template"
      Set objButton = .Add(, "btnOpen", "", tbrDefault, "imgOpen")
      objButton.ToolTipText = "Open Template"
      'Set objButton = .Add(, "btnSave", "", tbrDefault, "imgSave")
      Set objButton = .Add(, "btnSave", "", tbrDropdown, "imgSave")
      objButton.ToolTipText = "Save Template"
      objButton.Enabled = Not modMain.g_blnIsReadOnly
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnSave", "Save")
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnSaveAs", "Save As...")
      
      Set objButton = .Add(, "btnDelete", "", tbrDefault, "imgDelete")
      objButton.ToolTipText = "Delete Template"
      objButton.Enabled = Not modMain.g_blnIsReadOnly
      .Add , , , tbrSeparator
      
      Set objButton = .Add(, "btnObject", "", tbrDropdown, "imgObjects")
      objButton.ToolTipText = "Insert Object"
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnBreak", "Break")
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnHeading", "Heading")
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnFigure", "Figure")
      Set oButtonMenu = objButton.ButtonMenus.Add(, "btnDoc", "File")
      
      Set oButtonMenu = objButton.ButtonMenus.Add(, btnREX, REX_Template)
      oButtonMenu.Enabled = g_AllowREXAccess
      
'      If g_AllowREXAccess Then
'        Set objGroup = objTemplateManager.GetTemplateGroupByID(GroupID)
'        Set objGroups = objTemplateManager.GetTemplateGroupContents(objGroup)
'      End If
      
      .Add , , , tbrSeparator

      'Set objButton = .Add(, "btnChangeReportStyle", "", tbrDefault, "imgProperties")
      'objButton.ToolTipText = "Change Report Style"
      '.Add , , , tbrSeparator
      
      
      Set objButton = .Add(, "btnGenerate", "", tbrDefault, "imgGenerate")
      objButton.ToolTipText = "Generate Report"

'      .Add , , , tbrSeparator
'
'      Set objButton = .Add(, "btnCreateObject", "", tbrDefault, "imgObjects")
'      objButton.ToolTipText = "Create Object"

   End With
   
   ShowToolbarCaption False 'True
   
   'CoolBar1.Bands(1).MinHeight = tbrMain.Height - (Screen.TwipsPerPixelY * 1)
   'CoolBar1.Bands(1).MinHeight = tbrMain.ButtonHeight - (Screen.TwipsPerPixelY * 1)
   'CoolBar1.Refresh
   'Debug.Print tbrMain.Height, tbrMain.ButtonHeight, CoolBar1.Height, CoolBar1.Bands(1).MinHeight
'''''''''''''''''''''''''''''''
   
'   lvwSections.View = lvwReport 'lvwList 'lvwSmallIcon 'lvwReport 'lvwList
'
'   Set oListItem = lvwSections.ListItems.Add(, "Title", "Title")
'
'   lvwSections.ColumnHeaders.Add , , "Available Sections", lvwSections.Width - (Screen.TwipsPerPixelX * 4)
'   lvwSections.FullRowSelect = True
'   lvwSections.HideColumnHeaders = True
   
   'o.ListSubItems.Add
   
   tvwSections.FullRowSelect = True
   
   With tvwSections.Nodes
      .Clear
      .Add , , "Title", "Title"
      .Add , , "Table_Of_Contents", "Table Of Contents"
      .Add , , "Table_Of_Figures", "Table Of Figures"

''      .Add , , "Location_Details", "Location Details"
'      .Add , , "Participating_Interests", "Participating Interests"
'      .Add , , "Primary_Dates", "Primary Dates"
'      .Add , , "Well_Section_Dates", "Well Section Dates"
'      .Add , , "Well_Status", "Well Status"
'      .Add , , "Casing_Summary", "Casing Summary"
'      .Add , , "Hole_Summary", "Hole Summary"
'      .Add , , "Well_Completion_Details", "Well Completion Details"
'      .Add , , "Formation_Tops", "Formation Tops"
'      .Add , , "Wireline_Logging_Temperature_Summary", "Wireline Logging / Temperature Summary"
'      'lvwSections.ListItems.Add , "Wireline_Pressure_Summary", "Wireline Pressure Summary"
'      .Add , , "Sidewall_Core_Shot_Summary", "Sidewall Core Shot Summary"
'      'lvwSections.ListItems.Add , "Sidewall_Core_Recovery_Tabular_Summary", "Sidewall Core Recovery Tabular Summary"
'      .Add , , "Rotary_Coring_Summary", "Rotary Coring Summary"
'      'lvwSections.ListItems.Add , "Rotary_Core_Recovery_Tabular_Summary", "Rotary Core Recovery Tabular Summary"
'      .Add , , "LWD_Summary", "MWD / FEWD Interval Summary"
'      .Add , , "Coring_Summary", "Coring Summary"
'      .Add , , "Geological_Summary", "Geological Summary"
'      .Add , , "Drilling_Summary", "Drilling Summary"
      
      
      'Well Objects
      Set oNode = .Add(, , "HDR_WELL", "Well")
      'oNode.ForeColor = vbGrayText
      .Add oNode, tvwChild, "Location_Details", "Location Details"
      .Add oNode, tvwChild, "WELL_BottomHoleLocation", "Bottom Hole Location"
      .Add oNode, tvwChild, "WELL_Diary", "Well Diary"
      .Add oNode, tvwChild, "WELL_Operations", "Well Daily Operations"
      .Add oNode, tvwChild, "WELL_GasSummary", "Gas Summary"
      .Add oNode, tvwChild, "WELL_Intervals", "Lithology Intervals"
      .Add oNode, tvwChild, "WELL_HydrocarbonShows", "Hydrocarbon Shows"
      .Add oNode, tvwChild, "WELL_MudWater", "Water Based Mud Data"
      .Add oNode, tvwChild, "WELL_MudOil", "Oil Based Mud Data"
      .Add oNode, tvwChild, "WELL_BitRecord", "Bit Record"
      .Add oNode, tvwChild, "WELL_BitRecordRange", "Bit Record (Detailed)"
      .Add oNode, tvwChild, "WELL_Sketch", "Well Sketch"
      .Add oNode, tvwChild, "WELL_TimeVsDepth", "Time vs Depth"
      oNode.Expanded = True
      
      'Summaries (Well Index Sheet) Objects
      Set oNode = .Add(, , "HDR_SUM", "Summaries")
      .Add oNode, tvwChild, "Participating_Interests", "Participating Interests"
      .Add oNode, tvwChild, "Primary_Dates", "Primary Dates"
      .Add oNode, tvwChild, "Well_Section_Dates", "Well Section Dates"
      .Add oNode, tvwChild, "Well_Status", "Well Status"
      .Add oNode, tvwChild, "Casing_Summary", "Casing Summary"
      .Add oNode, tvwChild, "Hole_Summary", "Hole Summary"
      .Add oNode, tvwChild, "Well_Completion_Details", "Well Completion Details"
      .Add oNode, tvwChild, "Formation_Tops", "Formation Tops"
      .Add oNode, tvwChild, "Wireline_Logging_Temperature_Summary", "Wireline Logging / Temperature Summary"
'      'lvwSections.ListItems.Add , "Wireline_Pressure_Summary", "Wireline Pressure Summary"
      .Add oNode, tvwChild, "Sidewall_Core_Shot_Summary", "Sidewall Core Shot Summary"
'      'lvwSections.ListItems.Add , "Sidewall_Core_Recovery_Tabular_Summary", "Sidewall Core Recovery Tabular Summary"
      .Add oNode, tvwChild, "Rotary_Coring_Summary", "Rotary Coring Summary"
'      'lvwSections.ListItems.Add , "Rotary_Core_Recovery_Tabular_Summary", "Rotary Core Recovery Tabular Summary"
      .Add oNode, tvwChild, "LWD_Summary", "MWD / FEWD Interval Summary"
      .Add oNode, tvwChild, "Coring_Summary", "Coring Summary"
      .Add oNode, tvwChild, "Geological_Summary", "Geological Summary"
      .Add oNode, tvwChild, "Drilling_Summary", "Drilling Summary"
      
      'Cuttings
      .Add , , "Cuttings_Descriptions", "Cuttings Descriptions"
      
      'Wireline Objects
      Set oNode = .Add(, , "HDR_WL", "Wireline")
      oNode.Expanded = True
      
      .Add oNode, tvwChild, "WL_WellData", "Wireline General Well Data"
      .Add oNode, tvwChild, "WL_SuiteData", "Wireline Suite Data"
      .Add oNode, tvwChild, "WL_HoleData", "Wireline Hole Data"
      .Add oNode, tvwChild, "WL_Operations", "Wireline Operations"
   
      .Add oNode, tvwChild, "WL_Casing", "Wireline Casing Data"
      .Add oNode, tvwChild, "WL_WaterBaseMud", "Wireline Water Base Mud Data"
      .Add oNode, tvwChild, "WL_OilBaseMud", "Wireline Synthetic / Oil Base Mud Data"
      .Add oNode, tvwChild, "WL_Temp", "Wireline Temperature Data"
      .Add oNode, tvwChild, "WL_RunSummary", "Wireline Run Summary Data"
      .Add oNode, tvwChild, "WL_Horner", "Horner"
      
      'Sidewall Coring Objects
      Set oNode = .Add(, , "HDR_SWC", "SWC Shots")
      oNode.Expanded = True
      
      .Add oNode, tvwChild, "SWC_ShotHeader", "SWC Shot Header"
      .Add oNode, tvwChild, "SWC_ShotTotals", "SWC Shot Totals"
      .Add oNode, tvwChild, "SWC_Shots", "SWC Shots"
      .Add oNode, tvwChild, "SWC_Remarks", "SWC Remarks"
      .Add oNode, tvwChild, "SWC_Descriptions", "SWC Descriptions"
      
      'Wireline Pressure Objects
      Set oNode = .Add(, , "HDR_WLP", "Wireline Pressures")
      oNode.Expanded = True
      
      .Add oNode, tvwChild, "WLP_RunData", "Wireline Run Data"
      .Add oNode, tvwChild, "WLP_ToolData", "Wireline Tool Data"
      .Add oNode, tvwChild, "WLP_PressureData", "Wireline Pressure Data"
      
      
      'Wireline Pressure Sampling Objects
      Set oNode = .Add(, , "HDR_WLSPL", "Wireline Sampling")
      oNode.Expanded = True
      
      .Add oNode, tvwChild, "WLSPL_Header", "Sample Header"
      .Add oNode, tvwChild, "WLSPL_PreTest", "PreTest Data"
      .Add oNode, tvwChild, "WLSPL_Sampling", "Sampling Data"
      .Add oNode, tvwChild, "WLSPL_Chamber", "Chamber Data"
      .Add oNode, tvwChild, "WLSPL_GasSample", "HydroCarbon Gas Samples"
      .Add oNode, tvwChild, "WLSPL_HCSample", "HydroCarbon Fluid Samples"
      .Add oNode, tvwChild, "WLSPL_FluidSample", "Fluid Samples"
      
      'Rotary Sidewall Core Objects
      Set oNode = .Add(, , "HDR_RSWC", "Rotary SWC")
      .Add oNode, tvwChild, "RSWC_Data", "RSWC Data"
      .Add oNode, tvwChild, "RSWC_Descriptions", "RSWC Descriptions"
      oNode.Expanded = True
      
      'Coring Objects
      Set oNode = .Add(, , "HDR_CORE", "Coring")
      .Add oNode, tvwChild, "CORE_Header", "Core Header"
      .Add oNode, tvwChild, "CORE_Descriptions", "Core Descriptions"
      oNode.Expanded = True
      
      'Morning Report Objects (DGR)
      Set oNode = .Add(, , "HDR_DGR", "Daily Geological Report")
      .Add oNode, tvwChild, "DGR_Header", "Daily Header"
      .Add oNode, tvwChild, "DGR_Operations", "24 Hour Summary"
      .Add oNode, tvwChild, "DGR_H24Plan", "Planned 24 Hour Operations"
      .Add oNode, tvwChild, "DGR_CurrentOps", "Current Operation"
      .Add oNode, tvwChild, "DGR_Lithology", "Lithology"
      
      .Add oNode, tvwChild, "DGR_Fluorescence", "Hydrocarbon Fluorescence"
      .Add oNode, tvwChild, "DGR_GasSummary", "Gas Summary"
      .Add oNode, tvwChild, "DGR_GasSummaryRanged", "Gas Summary (Detailed)"
      .Add oNode, tvwChild, "DGR_Calcimetry", "Calcimetry"
      .Add oNode, tvwChild, "DGR_CalcSummary", "Calcimetry Summary"
      .Add oNode, tvwChild, "DGR_Formation", "Formation Pressure Estimation"
      .Add oNode, tvwChild, "DGR_Sample", "Sample Quality"
      .Add oNode, tvwChild, "DGR_MudLog", "Mud Logging Equipment / Personnel"
      .Add oNode, tvwChild, "DGR_MWD", "MWD"
      .Add oNode, tvwChild, "DGR_Wireline", "Wireline"
      .Add oNode, tvwChild, "DGR_Remarks", "Remarks"
      .Add oNode, tvwChild, "DGR_Geologists", "Geologists"
      oNode.Expanded = True
      
      'Formation Tops Objects
      Set oNode = .Add(, , "HDR_TOPS", "Formation Tops")
      .Add oNode, tvwChild, "TOP_Header", "Formation Header"
      .Add oNode, tvwChild, "TOP_Formations", "Formation Tops"
      
      'LWD Objects
      Set oNode = .Add(, , "HDR_LWD", "Logging While Drilling")
      .Add oNode, tvwChild, "LWD_RunData", "Run Data"
      .Add oNode, tvwChild, "LWD_Hole", "Hole Data"
      .Add oNode, tvwChild, "LWD_Drilling", "Drilling Data"
      .Add oNode, tvwChild, "LWD_Bit", "Bit Data"
      .Add oNode, tvwChild, "LWD_MudWater", "Water Based Mud"
      .Add oNode, tvwChild, "LWD_MudOil", "Oil Based Mud"
      .Add oNode, tvwChild, "LWD_Telemetry", "Telemetry Data"
      .Add oNode, tvwChild, "LWD_TelemetryBattery", "Telemetry Data Battery"
      .Add oNode, tvwChild, "LWD_Tool", "Tool Data"
      .Add oNode, tvwChild, "LWD_Acquisition", "Data Acquisition"
      .Add oNode, tvwChild, "LWD_Operations", "Operations Summary"
      .Add oNode, tvwChild, "LWD_TimeAnalysis", "Time Analysis Summary"
      
      oNode.Expanded = True
      
      'Lessons Objects
      Set oNode = .Add(, , "HDR_LESN", "Lessons")
      .Add oNode, tvwChild, "LESN_Formation", "Lessons By Formation"
      .Add oNode, tvwChild, "LESN_Category", "Lessons By Category"
      oNode.Expanded = True
      
      'Units Objects
      Set oNode = .Add(, , "HDR_UNIT", "Units")
      .Add oNode, tvwChild, "UNIT_Category", "Unit Categories Available"
      .Add oNode, tvwChild, "UNIT_Selected", "Unit Selections"
      oNode.Expanded = True
      
      'Discussion Objects
      Set oNode = .Add(, , "HDR_DISC", "Discussions")
      
      sSQL = "SELECT DisTypeID,DisName "
      sSQL = sSQL & " FROM LU_Discuss "
      sSQL = sSQL & " ORDER BY DisName "
      Set oRS = New ADODB.Recordset
      oRS.CursorLocation = adUseClient
      RWEB_Open
      oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set oRS.ActiveConnection = Nothing
      RWEB_Close
            
      Do While Not oRS.EOF
         .Add oNode, tvwChild, "DISC_" & oRS.Fields("DisTypeID").Value, oRS.Fields("DisName").Value
         oRS.MoveNext
      Loop
      
      oNode.Expanded = True
      
   End With
   
CollapseSections:
   tvwSections.Nodes("HDR_WL").Expanded = False
   tvwSections.Nodes("HDR_SWC").Expanded = False
   tvwSections.Nodes("HDR_WLP").Expanded = False
   tvwSections.Nodes("HDR_WLSPL").Expanded = False
   tvwSections.Nodes("HDR_RSWC").Expanded = False
   tvwSections.Nodes("HDR_CORE").Expanded = False
   tvwSections.Nodes("HDR_DGR").Expanded = False
   tvwSections.Nodes("HDR_UNIT").Expanded = False
   tvwSections.Nodes("HDR_WELL").Expanded = False
   tvwSections.Nodes("HDR_UNIT").Expanded = False
   tvwSections.Nodes("HDR_LWD").Expanded = False
   tvwSections.Nodes("HDR_LESN").Expanded = False
   tvwSections.Nodes("HDR_DISC").Expanded = False
   
   NewTemplate
   'tvwReport.Nodes.Clear
   'tvwReport.Nodes.Add , , "DOCROOT", "Document Template"
   'sReportTitle = "Report Title"
   
   UpdateParentHoles
   ReDim strStyleList(0) As String
   ReDim brokenTemplate(0) As String
   
   GetWellElevationCode g_WellID
   
exit_sub:
   ReleaseObject oRS
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   If InStr(1, Err.Description, "LU_Discuss") <> 0 Then
      Resume CollapseSections
   End If
   Resume exit_sub
End Sub


Private Sub Form_Resize()
   PositionControls
End Sub


Private Sub ShowToolbarCaption(ByVal bShow As Boolean)
      
   With tbrMain.Buttons
      If bShow Then
         .Item("btnNew").Caption = "New"
         .Item("btnOpen").Caption = "Open"
         .Item("btnSave").Caption = "Save"
         .Item("btnGenerate").Caption = "Generate"
         .Item("btnObject").Caption = "Insert"
      Else
         .Item("btnNew").Caption = ""
         .Item("btnOpen").Caption = ""
         .Item("btnSave").Caption = ""
         .Item("btnGenerate").Caption = ""
         .Item("btnObject").Caption = ""
      End If
   End With

End Sub


Private Sub PositionControls()
Dim sngClientTop As Single

   DoEvents
   
   tbrMain.Top = (Screen.TwipsPerPixelY * 2)
   CoolBar1.Bands(1).MinHeight = tbrMain.ButtonHeight '- (Screen.TwipsPerPixelY * 1)
   
   sngClientTop = 0
   
   sngClientTop = CoolBar1.Top + CoolBar1.Height
   If lblWarning.Visible Then
      lblWarning.Top = sngClientTop
      lblWarning.Left = 0
      lblWarning.Width = Me.ScaleWidth
      
      sngClientTop = CoolBar1.Top + CoolBar1.Height + lblWarning.Height
   End If
   
   'CancelButton.Left = Me.ScaleWidth - CancelButton.Width - (Screen.TwipsPerPixelX * 8)
   'CancelButton.Top = Me.ScaleHeight - CancelButton.Height - (Screen.TwipsPerPixelY * 8)
   
   sngClientTop = sngClientTop + (Screen.TwipsPerPixelY * 5)
   
   lblAvailSections.Left = (Screen.TwipsPerPixelX * 5)
   lblAvailSections.Top = sngClientTop '+ (Screen.TwipsPerPixelY * 7)
   lblAvailSections.Width = tvwSections.Width
   
   lblReportTemplate.Top = lblAvailSections.Top
   lblReportTemplate.Width = tvwReport.Width
   
   lblParams.Top = lblAvailSections.Top
   lblParams.Width = tvwParams.Width
   
   sngClientTop = sngClientTop + lblAvailSections.Height + (Screen.TwipsPerPixelX * 2)
   
   tvwSections.Left = (Screen.TwipsPerPixelX * 5)
   tvwSections.Top = sngClientTop '+ (Screen.TwipsPerPixelY * 7)
   tvwSections.Height = Me.ScaleHeight - tvwSections.Top - (Screen.TwipsPerPixelY * 4)
   
   tvwReport.Top = tvwSections.Top
   tvwReport.Height = tvwSections.Height
   
   tvwParams.Top = tvwSections.Top
   tvwParams.Height = tvwSections.Height
   
End Sub


'Private Sub lvwSections_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'   If Button = vbLeftButton Then
''      If Not bDragging Then
''         If Not (lvwSections.SelectedItem Is Nothing) Then
''            lvwSections.DragIcon = lvwSections.SelectedItem.CreateDragImage
''            bDragging = True
''            lvwSections.Drag vbBeginDrag
''         End If
''      End If
'   End If
'
'End Sub

Private Sub GenerateReport()
Dim vbWord As Object
Dim sWHAuto As String
Dim sWRAuto As String
Dim ofrmWLSuite As frmWLSuite
Dim bNeedWLSuite As Boolean
Dim bNeedSuiteRun As Boolean
Dim bNeedPressureRun As Boolean
Dim oNode As MSComctlLib.Node
Dim colNodes As Collection

   bNeedWLSuite = False
   bNeedSuiteRun = False
   
   On Error Resume Next
   Set vbWord = CreateObject("Word.Document")
   If Err.number <> 0 Then
      MsgBox "Microsoft Word not found", vbExclamation
      On Error GoTo 0
      ReleaseObject vbWord
            
      Exit Sub
   End If
   
   On Error GoTo 0
   ReleaseObject vbWord
   
   'Check if Wireline Suite needs selection
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
      Set colNodes = New Collection
      
      Set oNode = Me.tvwReport.Nodes("DOCROOT")
      
      Do While (Not oNode Is Nothing)
         
         If Not (oNode.Child Is Nothing) Then
            colNodes.Add oNode.Key
            Set oNode = oNode.Child
         ElseIf Not (oNode.Next Is Nothing) Then
            Set oNode = oNode.Next
         Else
            If colNodes.Count > 0 Then
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     Set oNode = Me.tvwReport.Nodes(colNodes(colNodes.Count))
                     colNodes.Remove colNodes.Count
                     If Not (oNode.Next Is Nothing) Then
                        Set oNode = oNode.Next
                        Exit Do
                     Else
                        Set oNode = Nothing
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            Else
               Set oNode = Nothing
            End If
         End If
         
         'iLevel = colNodes.Count
         
         If Not (oNode Is Nothing) Then
            Select Case oNode.Key
               Case "WL_WellData":     bNeedWLSuite = True
               Case "WL_HoleData":     bNeedWLSuite = True
               Case "WL_Operations":   bNeedWLSuite = True
               Case "WL_Casing":       bNeedWLSuite = True
               Case "WL_WaterBaseMud": bNeedWLSuite = True
               Case "WL_OilBaseMud":   bNeedWLSuite = True
               Case "WL_Temp":         bNeedWLSuite = True
               Case "WL_RunSummary":   bNeedWLSuite = True
            
               Case "SWC_ShotHeader":     bNeedSuiteRun = True
               Case "SWC_ShotTotals":     bNeedSuiteRun = True
               Case "SWC_Shots":          bNeedSuiteRun = True
               Case "SWC_Remarks":        bNeedSuiteRun = True
               Case "SWC_Descriptions":        bNeedSuiteRun = True
               
               Case "WLP_PressureData":   bNeedPressureRun = True
            
            End Select
         End If
      
         If bNeedWLSuite Or bNeedSuiteRun Or bNeedPressureRun Then
            Exit Do
         End If
      Loop
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
   
   bNeedWLSuite = False
   bNeedSuiteRun = False
   bNeedPressureRun = False
   
   If bNeedWLSuite Or bNeedSuiteRun Then
      Set ofrmWLSuite = New frmWLSuite
      'Load frmWLSuite
      
      If bNeedSuiteRun Then
         ofrmWLSuite.bSelectRun = True
      End If
      
      ofrmWLSuite.Show vbModal, Me
      If Not ofrmWLSuite.bOK Then
         ReleaseObject ofrmWLSuite
         Exit Sub
      Else
         sWHAuto = ofrmWLSuite.sWHAutoID
         sWRAuto = ofrmWLSuite.sWRAutoID
         ReleaseObject ofrmWLSuite
      End If
   End If
   
'Exit Sub
   
   On Error GoTo err_handler
   
   Me.MousePointer = vbHourglass
   
   Load frmReportGenerate
   
   Set frmReportGenerate.colWHAuto = New Collection
   Set frmReportGenerate.colWRAuto = New Collection
   Set frmReportGenerate.colWLPAuto = New Collection
   Set frmReportGenerate.colRSWCAuto = New Collection
   Set frmReportGenerate.colCoreAuto = New Collection
   Set frmReportGenerate.colDGRAuto = New Collection
   Set frmReportGenerate.colLWDAuto = New Collection
   
   SetupReportParams "Morning Report", frmReportGenerate.colDGRAuto
   SetupReportParams "Wireline", frmReportGenerate.colWHAuto
   SetupReportParams "Sidewall Core", frmReportGenerate.colWRAuto
   SetupReportParams "Wireline Pressure", frmReportGenerate.colWLPAuto
   SetupReportParams "Rotary Sidewall Core", frmReportGenerate.colRSWCAuto
   SetupReportParams "Coring", frmReportGenerate.colCoreAuto
   SetupReportParams "LWD", frmReportGenerate.colLWDAuto
      
   On Error GoTo err_handler
   
   frmReportGenerate.sReportName = sReportTitle
   frmReportGenerate.sHeadingLogo = sHeadingLogo
   
   frmReportGenerate.sWHAuto = sWHAuto
   frmReportGenerate.sWRAuto = sWRAuto
   
   Set frmReportGenerate.ReportNodes = Me.tvwReport.Nodes
   Set frmReportGenerate.stdFuncs = Me.stdFuncs

   'frmReportGenerate.sPreparedBy = txtPreparedBy
   
   Me.MousePointer = vbHourglass
   frmReportGenerate.Show vbModal
   
   
exit_sub:
   ReleaseObject frmReportGenerate
   Me.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   MsgBox "Error occurred: " & Err.number & vbCrLf & vbCrLf & Err.Description
   Resume exit_sub

End Sub



Private Sub tbrMain_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
   
   Select Case ButtonMenu.Key
      
      Case "btnSave":
         SaveTemplate
      Case "btnSaveAs":
         SaveTemplateAs
      
      Case "btnHeading":
         AddHeading
         
      Case "btnFigure":
         AddFigure
         
      Case "btnDoc":
         AddDocument
         
      Case "btnBreak":
         AddSectionBreak
         
      Case "btnOperator":
'         AddFieldOperator
         
      Case "btnReportTitle":
'         AddFieldReportTitle
         
      Case "btnWell":
'         AddFieldWell

      Case btnREX:
        AddREXTemplate
         
   End Select
   
End Sub


Private Sub tvwParams_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub tvwParams_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
   bOkToDrag = False
   tvwReport.Drag vbEndDrag
   If bDragging Then
      bDragging = False
   End If

End Sub


Private Sub tvwParams_NodeCheck(ByVal Node As MSComctlLib.Node)
Dim oNode As MSComctlLib.Node

   If Node.Children Then
      Set oNode = Node.Child
      Do While Not (oNode Is Nothing)
         oNode.Checked = Node.Checked
         Set oNode = oNode.Next
      Loop
   End If
End Sub


Private Sub tvwReport_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
'   If Left$(tvwReport.SelectedItem.Key, 8) = "SECTHDR-" Then
'   ElseIf Left$(tvwReport.SelectedItem.Key, 7) = "DOCHDR-" Then
'   Else
'      Cancel = True
'   End If
End Sub


Private Sub tvwReport_DblClick()
Dim sNodeKey As String
Dim oRepObj As CReportObject
Dim oTempProp As frmTemplatePropeties
Dim frmAddFigure As frmFigure
Dim frmAddDoc As frmFigure

   tvwReport.DropHighlight = tvwReport.HitTest(mMouseDownX, mMouseDownY)
       'Make sure we are over a Node
   If Not tvwReport.DropHighlight Is Nothing Then
      tvwReport.SelectedItem = tvwReport.HitTest(mMouseDownX, mMouseDownY)
      sNodeKey = tvwReport.SelectedItem.Key
      
      If Left$(sNodeKey, 7) = "DOCROOT" Then
         tvwReport.SelectedItem.Expanded = True
         
         'Load frmTemplatePropeties
         Set oTempProp = New frmTemplatePropeties
         With oTempProp
            .OperationMode = tpmProperties
            .TemplateName = tvwReport.SelectedItem.Text
            '.txtTemplateName.Text = .TemplateName
            .ReportTitle = sReportTitle
            .HeadingLogo = sHeadingLogo
            '.txtReportTitle.Text = .ReportTitle
            
            Set .oSection = stdFuncs.CSections("DOCMARGIN")
            
            .Show vbModal, Me
            
            If .ReturnOK Then
               tvwReport.Nodes(sNodeKey).Text = .TemplateName
               sReportTitle = .ReportTitle
               sHeadingLogo = .HeadingLogo
            End If
         End With
         
         ReleaseObject oTempProp
         
      ElseIf Left$(sNodeKey, 6) = "BREAK-" Then
         tvwReport.SelectedItem.Expanded = True
         Load frmSection
         
         With frmSection
            .Properties.SectionName = stdFuncs.CSections(sNodeKey).SectionName
            .Properties.StartNewPage = stdFuncs.CSections(sNodeKey).StartNewPage
            .Properties.OrientationLandscape = stdFuncs.CSections(sNodeKey).OrientationLandscape
            .Properties.Unit = stdFuncs.CSections(sNodeKey).Unit
            .Properties.MarginTop = stdFuncs.CSections(sNodeKey).MarginTop
            .Properties.MarginLeft = stdFuncs.CSections(sNodeKey).MarginLeft
            .Properties.MarginBottom = stdFuncs.CSections(sNodeKey).MarginBottom
            .Properties.MarginRight = stdFuncs.CSections(sNodeKey).MarginRight
            
            .Initialise
            
'            .txtSectionName.Text = .sSectionName
'            If .bStartNewPage Then
'               .chkNewPage.Value = vbChecked
'            Else
'               .chkNewPage.Value = vbUnchecked
'            End If
'            If .bOrientationLandscape Then
'               .optOrientation(1).Value = True
'            Else
'               .optOrientation(0).Value = True
'            End If
            
            .Show vbModal, Me
            
            If .bOK Then
               stdFuncs.CSections(sNodeKey).SectionName = .Properties.SectionName
               stdFuncs.CSections(sNodeKey).StartNewPage = .Properties.StartNewPage
               stdFuncs.CSections(sNodeKey).OrientationLandscape = .Properties.OrientationLandscape
               
               stdFuncs.CSections(sNodeKey).Unit = .Properties.Unit
               
               stdFuncs.CSections(sNodeKey).MarginTop = .Properties.MarginTop
               stdFuncs.CSections(sNodeKey).MarginLeft = .Properties.MarginLeft
               stdFuncs.CSections(sNodeKey).MarginBottom = .Properties.MarginBottom
               stdFuncs.CSections(sNodeKey).MarginRight = .Properties.MarginRight
               
               'tvwReport.Nodes(sNodeKey).Text = .sSectionName
            End If
         End With
         
         ReleaseObject frmSection
      
      'ElseIf Left$(sNodeKey, 5) = "DISC_" Or (Left$(sNodeKey, 6) = "HEADER") Or (sNodeKey = "Table_Of_Contents") Or (sNodeKey = "Table_Of_Figures") Or (sNodeKey = "Geological_Summary") Or (sNodeKey = "Drilling_Summary") Then
      ElseIf (Left$(sNodeKey, 6) = "HEADER") Or (sNodeKey = "Table_Of_Contents") Or (sNodeKey = "Table_Of_Figures") Or (sNodeKey = "Geological_Summary") Or (sNodeKey = "Drilling_Summary") Then
         tvwReport.SelectedItem.Expanded = True
         
         Load frmHeading
         
         With frmHeading
            .sHeadingCaption = tvwReport.Nodes(sNodeKey).Text
            .txtHeadingCaption.Text = .sHeadingCaption
            
            .Show vbModal, Me
         
            If .bOK Then
               tvwReport.Nodes(sNodeKey).Text = .sHeadingCaption
            End If
         
         End With
         
         ReleaseObject frmHeading
      
      ElseIf Left$(sNodeKey, 6) = "FIGHDR" Then
         tvwReport.SelectedItem.Expanded = True
         
         'Load frmFigure
         Set frmAddFigure = New frmFigure
         With frmAddFigure
            .OperationMode = InsertFigure
            .sFileLocation = stdFuncs.CFigures(sNodeKey).FileName
            .sFileCaption = stdFuncs.CFigures(sNodeKey).Caption
            .txtFigure.Text = .sFileLocation
            .txtCaption.Text = .sFileCaption
            
            .Show vbModal, Me
            
            If .bOK Then
               stdFuncs.CFigures(sNodeKey).FileName = .sFileLocation
               stdFuncs.CFigures(sNodeKey).Caption = .sFileCaption
               '      Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, sCaption)
               'tvwReport.Nodes.Add "DOCROOT", tvwChild, sKey, sCaption
               tvwReport.Nodes(sNodeKey).Text = "Figure: " & .sFileCaption
               
            End If
         End With
         ReleaseObject frmAddFigure
      ElseIf Left$(sNodeKey, 3) = "REX" Then
        Dim oREX As Object
        Set oREX = InstantiateREXObject(g_ConnectionString, g_UserID, g_UnitStr, g_HoleID)
         
        Dim objTemplate As Object
        Set objTemplate = oREX.OpenTemplateDialog(1) 'DialogOpen
         
        If Not objTemplate Is Nothing Then
          Dim sOldNodeKey As String
          Dim sNewNodeKey As String
          sOldNodeKey = sNodeKey
          sNewNodeKey = "REX-" & objTemplate.TemplateID
          tvwReport.Nodes(sNodeKey).Text = "REX: " & objTemplate.CustomName
          tvwReport.Nodes(sNodeKey).Key = sNewNodeKey
          stdFuncs.CREX.Remove sOldNodeKey
          stdFuncs.CREX.Add sNewNodeKey, sNewNodeKey
        End If

      ElseIf Left$(sNodeKey, 6) = "DOCHDR" Then
         tvwReport.SelectedItem.Expanded = True
         
         Set frmAddDoc = New frmFigure
         With frmAddDoc
            .OperationMode = InsertFile
            .sFileLocation = stdFuncs.CFiles(sNodeKey).FileName
            .sFileCaption = stdFuncs.CFiles(sNodeKey).Caption
            .txtFigure.Text = .sFileLocation
            .txtCaption.Text = .sFileCaption
            
            .Show vbModal, Me
            
            If .bOK Then
               stdFuncs.CFiles(sNodeKey).FileName = .sFileLocation
               stdFuncs.CFiles(sNodeKey).Caption = .sFileCaption
               '      Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, sCaption)
               'tvwReport.Nodes.Add "DOCROOT", tvwChild, sKey, sCaption
               tvwReport.Nodes(sNodeKey).Text = "Document: " & .sFileCaption
               
            End If
         End With
         ReleaseObject frmAddDoc
      Else
'        ElseIf sNodeKey = "Participating_Interests" Then
         On Error Resume Next
         ReleaseObject oRepObj
         
         Set oRepObj = stdFuncs.CReportObjects(sNodeKey)
         
         If Not (oRepObj Is Nothing) Then
            tvwReport.SelectedItem.Expanded = True
            
            Load frmObjectProperties
            
            With frmObjectProperties
               .LoadReportObject stdFuncs.CReportObjects(sNodeKey)
               .Show vbModal, Me
               If .ReturnOK Then
                  tvwReport.Nodes(sNodeKey).Text = .HeadingCaption
               End If
            End With
            
         End If
         ReleaseObject oRepObj
         ReleaseObject frmObjectProperties
      
      End If
   End If
   
   Set tvwReport.DropHighlight = Nothing
   
   ReleaseObject oRepObj
   ReleaseObject oTempProp
   ReleaseObject frmAddFigure
   ReleaseObject frmAddDoc
End Sub

Private Sub tvwReport_DragDrop(Source As Control, X As Single, y As Single)
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sKey As String

   bDragging = False
   bOkToDrag = False
   bChangesMade = True
      
   If Source.Name = "lvwSections" Then
      On Error Resume Next
      Set oItem = Source.SelectedItem
      If Not (oItem Is Nothing) Then
         On Error Resume Next
         Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oItem.Key, oItem.Text)
         If Err.number <> 0 Then
            oNode.EnsureVisible
            
            If oItem.Key = "Participating_Interests" Then
               stdFuncs.CReportObjects.Add oItem.Text, 50, oItem.Key
               stdFuncs.CReportObjects("Participating_Interests").CLayers.Add "Layer1", "Layer1"
               stdFuncs.CReportObjects("Participating_Interests").CLayers("Layer1").CComponents.Add "Joint Venture Partner", 60, "JVP"
               stdFuncs.CReportObjects("Participating_Interests").CLayers("Layer1").CComponents.Add "Interest %", 40, "Pct"
            End If
            
         End If
      End If
      On Error GoTo 0
      Exit Sub
   End If
        If Not (tvwReport.DropHighlight Is Nothing) Then
        
         If moNode.Key = tvwReport.DropHighlight.Key Then
            GoTo exit_sub
         End If

         Set oPrevNode = tvwReport.DropHighlight
         Set oMoveNode = moNode
         
         sKey = oMoveNode.Key
         
         If Not (oPrevNode Is Nothing) Then
            On Error Resume Next
            Set oMoveNode.Parent = oPrevNode
         End If
        
        End If
        
exit_sub:
        Set tvwReport.DropHighlight = Nothing
        Set moNode = Nothing
End Sub

Private Sub tvwReport_DragOver(Source As Control, X As Single, y As Single, State As Integer)
        Set tvwReport.DropHighlight = tvwReport.HitTest(X, y)
        mfX = X
        mfY = y
        If y > 0 And y < 100 Then 'scroll up
          m_iScrollDir = -1
        ElseIf y > (tvwReport.Height - 200) And y < tvwReport.Height Then
        'scroll down
          m_iScrollDir = 1
        Else
        End If
End Sub

Private Sub tvwReport_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
   bOkToDrag = False
   mMouseDownX = X
   mMouseDownY = y
   
       tvwReport.DropHighlight = tvwReport.HitTest(X, y)
       'Make sure we are over a Node
       If Not tvwReport.DropHighlight Is Nothing Then
          tvwReport.SelectedItem = tvwReport.HitTest(X, y)
          Set moNode = tvwReport.SelectedItem ' Set the item being dragged.
          bOkToDrag = True
       End If
       Set tvwReport.DropHighlight = Nothing
End Sub

Private Sub tvwReport_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
   If Button = vbLeftButton Then
      If Not bDragging And bOkToDrag Then
         If Not (tvwReport.SelectedItem Is Nothing) Then
            tvwReport.DragIcon = tvwReport.SelectedItem.CreateDragImage
            bDragging = True
            tvwReport.Drag vbBeginDrag
         End If
      End If
   End If
End Sub

Private Sub tvwReport_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
   bOkToDrag = False
   tvwReport.Drag vbEndDrag
   If bDragging Then
      bDragging = False
   End If
End Sub


Sub NewTemplate()
Dim oSection As CSection
Dim oNode As MSComctlLib.Node

   sCurrTemplateID = ""
   
   For Each oNode In tvwSections.Nodes
      oNode.ForeColor = vbWindowText
   Next
   
   If Not (stdFuncs Is Nothing) Then
      If Not (stdFuncs.CFigures Is Nothing) Then
         Do While stdFuncs.CFigures.Count > 0
            stdFuncs.CFigures.Remove 1
         Loop
      End If
      If Not (stdFuncs.CReportObjects Is Nothing) Then
         Do While stdFuncs.CReportObjects.Count > 0
            stdFuncs.CReportObjects.Remove 1
         Loop
      End If
      If Not (stdFuncs.CSections Is Nothing) Then
         Do While stdFuncs.CSections.Count > 0
            stdFuncs.CSections.Remove 1
         Loop
      End If
      If Not (stdFuncs.CTexts Is Nothing) Then
         Do While stdFuncs.CTexts.Count > 0
            stdFuncs.CTexts.Remove 1
         Loop
      End If
      
      If Not (stdFuncs.CREX Is Nothing) Then
         Do While stdFuncs.CREX.Count > 0
            stdFuncs.CREX.Remove 1
         Loop
      End If
   End If
   
   tvwReport.Nodes.Clear
   tvwParams.Nodes.Clear
   
   tvwReport.Nodes.Add , , "DOCROOT", "Report Template", "imgTemplate"
   sReportTitle = "Report Title"
   sHeadingLogo = ""
   
   If Not (stdFuncs Is Nothing) Then
      Set oSection = stdFuncs.CSections.Add("Doc Margins", False, False, "DOCMARGIN")
      oSection.Unit = 0
      oSection.MarginTop = 2.5
      oSection.MarginLeft = 2.5
      oSection.MarginBottom = 2.5
      oSection.MarginRight = 1.5
   End If
   
    g_SavedTemplateName = ""
End Sub


Sub LoadTemplate(ByVal sTemplateID As String)
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim oRSSection As ADODB.Recordset
'Dim sTemplateID As String
Dim sSectionID As String
Dim oObjectRS As ADODB.Recordset

Dim oNodeKey As String
Dim dtDateTime As Date
Dim oNode As MSComctlLib.Node
Dim lCurLevel As Long
Dim lThisLevel As Long

Dim bStartNewPage As Boolean
Dim bOrientationLandscape As Boolean
Dim sRptObjType As String
Dim bShowHeading As Boolean
Dim oSection As CSection
Dim tmpNode As MSComctlLib.Node
Dim sTempKey As String

   Screen.MousePointer = vbHourglass
   
   On Error GoTo err_handler
   
   NewTemplate
   
   Set oNode = tvwReport.Nodes("DOCROOT")
   
   
   sSQL = "SELECT TemplateID,TemplateName,ReportTitle, HeadingLogo "
   sSQL = sSQL & " FROM RPT_Template "
   sSQL = sSQL & " WHERE TemplateID=" & SqlChar(sTemplateID)
   Set oRS = New ADODB.Recordset
   oRS.CursorLocation = adUseClient
   RWEB_Open
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   
   sCurrTemplateID = oRS.Fields("TemplateID").Value
   sTemplateID = sCurrTemplateID
   
   oNode.Text = oRS.Fields("TemplateName").Value
   
   If Not IsNull(oRS.Fields("ReportTitle").Value) Then
      sReportTitle = oRS.Fields("ReportTitle").Value
   Else
      sReportTitle = ""
   End If
   
   If Not IsNull(oRS.Fields("HeadingLogo").Value) Then
      sHeadingLogo = oRS.Fields("HeadingLogo").Value
   Else
      sHeadingLogo = ""
   End If
   
   
   sSQL = "SELECT * FROM RPT_Object "
   sSQL = sSQL & " WHERE TemplateID=" & SqlChar(sTemplateID)
   sSQL = sSQL & " ORDER BY Seq"
   Set oRS = New ADODB.Recordset
   oRS.CursorLocation = adUseClient
   RWEB_Open
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   
   'sSQL = "SELECT * FROM RPT_Object "
   'sSQL = sSQL & " WHERE SectionID=" & SqlChar(sTemplateID)
   'sSQL = sSQL & " ORDER BY Seq"
   'Set oRS = New ADODB.Recordset
   'oRS.Open sSQL, g_Conn
   
   lCurLevel = 1
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         oNodeKey = "aNode"
         
         sSectionID = oRS.Fields("ObjectID").Value
         If Not IsNull(oRS.Fields("ObjectLevel").Value) Then
            lThisLevel = oRS.Fields("ObjectLevel").Value
         End If
         
         If lThisLevel < 1 Then
            lThisLevel = 1
         End If
         
         sRptObjType = Trim$(oRS.Fields("ObjectType").Value)
         
         If Left$(sRptObjType, 3) = "WL_" Or (sRptObjType = "HEADER-WL") Then
            AddWirelineParams
         ElseIf Left$(sRptObjType, 4) = "SWC_" Or (sRptObjType = "HEADER-SWC") Then
            If sRptObjType <> "SWC_SUM" Then
               AddSidewallCoreParams
            End If
         ElseIf Left$(sRptObjType, 5) = "RSWC_" Or (sRptObjType = "HEADER-RSW") Then
            If sRptObjType <> "RSWC_SUM" Then
               AddRotarySidewallCoreParams
            End If
         ElseIf Left$(sRptObjType, 4) = "WLP_" Or (sRptObjType = "HEADER-WLP") Or (Left$(sRptObjType, 6) = "WLSPL_") Or (sRptObjType = "HEADER-WSP") Then
            AddWirelinePressureParams
         ElseIf Left$(sRptObjType, 5) = "CORE_" Or (sRptObjType = "HEADER-COR") Then
            If (sRptObjType <> "CORE_SUM") Then
               AddCoringParams
            End If
         ElseIf Left$(sRptObjType, 4) = "DGR_" Or (sRptObjType = "HEADER-DGR") Then
            AddParamsDGR
         ElseIf Left$(sRptObjType, 4) = "LWD_" Or (sRptObjType = "HEADER-LWD") Then
            If (sRptObjType <> "LWD_SUM") Then
               AddParamsLWD
            End If
         End If
         
         If Left$(oRS.Fields("ObjectType").Value, 5) = "TITLE" Then
            Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, "Title", "Title")
         
         ElseIf Left$(oRS.Fields("ObjectType").Value, 3) = "TOC" Then
            Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, "Table_Of_Contents", oRS.Fields("SectionName").Value)
         
         ElseIf Left$(oRS.Fields("ObjectType").Value, 3) = "TOF" Then
            Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, "Table_Of_Figures", oRS.Fields("SectionName").Value)
         
         ElseIf oRS.Fields("ObjectType").Value = "GEO_SUM" Then
            'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, "Geological_Summary", oRS.Fields("SectionName").Value)
            oNodeKey = "Geological_Summary"
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  If Not (oNode.Parent Is Nothing) Then
                     lCurLevel = lCurLevel - 1
                     Set oNode = oNode.Parent
                  Else
                     Exit Do
                  End If
               Loop
               If lThisLevel = 1 Then
                  Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
            
            'oNode.EnsureVisible
         
         ElseIf oRS.Fields("ObjectType").Value = "DRILL_SUM" Then
            'Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, "Drilling_Summary", oRS.Fields("SectionName").Value)
            oNodeKey = "Drilling_Summary"
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  If Not (oNode.Parent Is Nothing) Then
                     lCurLevel = lCurLevel - 1
                     Set oNode = oNode.Parent
                  Else
                     Exit Do
                  End If
               Loop
               If lThisLevel = 1 Then
                  Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
            'oNode.EnsureVisible
         
         ElseIf (sRptObjType = "LOC_DETAIL") Or (sRptObjType = "PART_INT") Or (sRptObjType = "PRIM_DATE") Or (sRptObjType = "WELSEC_DTE") Or (sRptObjType = "WELL_STAT") _
            Or (sRptObjType = "CASING_SUM") Or (sRptObjType = "HOLE_SUM") Or (sRptObjType = "WELL_COMP") _
            Or (sRptObjType = "FORM_TOPS") Or (sRptObjType = "LOG_SUM") _
            Or (sRptObjType = "SWC_SUM") Or (sRptObjType = "SWC_TBSUM") Or (sRptObjType = "RSWC_SUM") Or (sRptObjType = "RSWC_TBSUM") _
            Or (sRptObjType = "LWD_SUM") Or (sRptObjType = "CORE_SUM") Or (sRptObjType = "CUT_DESC") _
            Or (sRptObjType = "WL_WELLDAT") Or (sRptObjType = "WL_SUITDAT") Or (sRptObjType = "WL_HOLEDAT") Or (sRptObjType = "WL_OPS") _
            Or (sRptObjType = "WL_CASING") Or (sRptObjType = "WL_H2OMUD") Or (sRptObjType = "WL_OILMUD") _
            Or (sRptObjType = "WL_TEMP") Or (sRptObjType = "WL_RUNSUM") _
            Or (sRptObjType = "SWC_HEAD") Or (sRptObjType = "SWC_TOTL") Or (sRptObjType = "SWC_SHOTS") _
            Or (sRptObjType = "SWC_REM") Or (sRptObjType = "SWC_DESC") _
            Or (sRptObjType = "WLP_RUN") Or (sRptObjType = "WLP_TOOL") Or (sRptObjType = "WLP_PRESS") _
            Or (sRptObjType = "WLSPL_PRE") Or (sRptObjType = "WLSPL_SAMP") Or (sRptObjType = "WLSPL_CHAM") _
            Or (sRptObjType = "WLSPL_GAS") Or (sRptObjType = "WLSPL_HC") Or (sRptObjType = "WLSPL_FLU") _
            Or (sRptObjType = "RSWC_DATA") Or (sRptObjType = "RSWC_DESC") _
            Or (sRptObjType = "CORE_HEAD") Or (sRptObjType = "CORE_DESC") _
            Or (sRptObjType = "WELL_DIARY") Or (sRptObjType = "WELL_OPS") Or (sRptObjType = "WELL_GAS") Or (sRptObjType = "WELL_INT") Or (sRptObjType = "WELL_SHOW") Or (sRptObjType = "WELL_MUDW") Or (sRptObjType = "WELL_MUDO") Or (sRptObjType = "WELL_BIT") Or (sRptObjType = "WELL_BITRN") Or (sRptObjType = "WELL_BLOCN") _
            Or (sRptObjType = "DGR_HEAD") Or (sRptObjType = "DGR_OPS") Or (sRptObjType = "DGR_24PLAN") Or (sRptObjType = "DGR_COPS") Or (sRptObjType = "DGR_LITH") Or (sRptObjType = "DGR_FLUORO") _
            Or (sRptObjType = "DGR_FORM") Or (sRptObjType = "DGR_SAMPLE") Or (sRptObjType = "DGR_MUDLOG") Or (sRptObjType = "DGR_MWD") Or (sRptObjType = "DGR_WLINE") Or (sRptObjType = "DGR_REMARK") Or (sRptObjType = "DGR_GEO") _
            Or (sRptObjType = "DGR_GAS") Or (sRptObjType = "DGR_GASRNG") Or (sRptObjType = "DGR_CALC") Or (sRptObjType = "DGR_CALCSM") _
            Or (sRptObjType = "UNIT_CAT") Or (sRptObjType = "UNIT_SEL") _
            Or (sRptObjType = "LWD_RUN") Or (sRptObjType = "LWD_HOLE") Or (sRptObjType = "LWD_DRILL") Or (sRptObjType = "LWD_BIT") Or (sRptObjType = "LWD_MUDW") Or (sRptObjType = "LWD_MUDO") Or (sRptObjType = "LWD_TEL") Or (sRptObjType = "LWD_TELBAT") Or (sRptObjType = "LWD_TOOL") Or (sRptObjType = "LWD_ACQ") Or (sRptObjType = "LWD_OPS") Or (sRptObjType = "LWD_TIME") _
            Or (sRptObjType = "LESN_FORM") Or (sRptObjType = "LESN_CAT") _
            Or (sRptObjType = "TOPS_HEAD") Or (sRptObjType = "TOPS_FORM") _
            Then
            
            Select Case sRptObjType
               Case "LOC_DETAIL":     oNodeKey = "Location_Details"
               Case "PART_INT":     oNodeKey = "Participating_Interests"
               Case "PRIM_DATE":    oNodeKey = "Primary_Dates"
               Case "WELSEC_DTE":    oNodeKey = "Well_Section_Dates"
               Case "WELL_STAT":    oNodeKey = "Well_Status"
               Case "CASING_SUM":    oNodeKey = "Casing_Summary"
               Case "HOLE_SUM":    oNodeKey = "Hole_Summary"
               Case "WELL_COMP":    oNodeKey = "Well_Completion_Details"
               Case "FORM_TOPS":    oNodeKey = "Formation_Tops"
               Case "LOG_SUM":    oNodeKey = "Wireline_Logging_Temperature_Summary"
            
               Case "SWC_SUM":    oNodeKey = "Sidewall_Core_Shot_Summary"
               Case "SWC_TBSUM":    oNodeKey = "Sidewall_Core_Recovery_Tabular_Summary"
               Case "RSWC_SUM":    oNodeKey = "Rotary_Coring_Summary"
               Case "RSWC_TBSUM":    oNodeKey = "Rotary_Core_Recovery_Tabular_Summary"
            
               Case "LWD_SUM":      oNodeKey = "LWD_Summary"
               Case "CORE_SUM":     oNodeKey = "Coring_Summary"
               Case "CUT_DESC":     oNodeKey = "Cuttings_Descriptions"
            
               'Wireline Objects
               Case "WL_WELLDAT":   oNodeKey = "WL_WellData"
               Case "WL_SUITDAT":   oNodeKey = "WL_SuiteData"
               Case "WL_HOLEDAT":   oNodeKey = "WL_HoleData"
               Case "WL_OPS":       oNodeKey = "WL_Operations"
               
               Case "WL_CASING":    oNodeKey = "WL_Casing"
               Case "WL_H2OMUD":    oNodeKey = "WL_WaterBaseMud"
               Case "WL_OILMUD":    oNodeKey = "WL_OilBaseMud"
               Case "WL_TEMP":      oNodeKey = "WL_Temp"
               Case "WL_RUNSUM":    oNodeKey = "WL_RunSummary"
            
               'Sidewall Core Objects
               Case "SWC_HEAD":     oNodeKey = "SWC_ShotHeader"
               Case "SWC_TOTL":     oNodeKey = "SWC_ShotTotals"
               Case "SWC_SHOTS":    oNodeKey = "SWC_Shots"
               Case "SWC_REM":      oNodeKey = "SWC_Remarks"
               Case "SWC_DESC":     oNodeKey = "SWC_Descriptions"
            
               'Wireline Pressure Objects
               Case "WLP_RUN":    oNodeKey = "WLP_RunData"
               Case "WLP_TOOL":      oNodeKey = "WLP_ToolData"
               Case "WLP_PRESS":     oNodeKey = "WLP_PressureData"
            
               'Wireline Pressure Sample Objects
               Case "WLSPL_PRE":    oNodeKey = "WLSPL_PreTest"
               Case "WLSPL_SAMP":      oNodeKey = "WLSPL_Sampling"
               Case "WLSPL_CHAM":     oNodeKey = "WLSPL_Chamber"
               Case "WLSPL_GAS":    oNodeKey = "WLSPL_GasSample"
               Case "WLSPL_HC":      oNodeKey = "WLSPL_HCSample"
               Case "WLSPL_FLU":     oNodeKey = "WLSPL_FluidSample"
            
               'Rotary Sidewall Core Objects
               Case "RSWC_DATA":     oNodeKey = "RSWC_Data"
               Case "RSWC_DESC":     oNodeKey = "RSWC_Descriptions"
            
               'Coring Objects
               Case "CORE_HEAD":     oNodeKey = "CORE_Header"
               Case "CORE_DESC":     oNodeKey = "CORE_Descriptions"
            
               'Well Objects
               Case "WELL_DIARY":      oNodeKey = "WELL_Diary"
               Case "WELL_OPS":        oNodeKey = "WELL_Operations"
               Case "WELL_GAS":        oNodeKey = "WELL_GasSummary"
               Case "WELL_INT":        oNodeKey = "WELL_Intervals"
               Case "WELL_SHOW":       oNodeKey = "WELL_HydrocarbonShows"
               Case "WELL_MUDW":       oNodeKey = "WELL_MudWater"
               Case "WELL_MUDO":       oNodeKey = "WELL_MudOil"
               Case "WELL_BIT":        oNodeKey = "WELL_BitRecord"
               Case "WELL_BITRN":      oNodeKey = "WELL_BitRecordRange"
               Case "WELL_BLOCN":      oNodeKey = "WELL_BottomHoleLocation"
              
               'DGR Objects
               Case "DGR_HEAD":        oNodeKey = "DGR_Header"
               Case "DGR_OPS":         oNodeKey = "DGR_Operations"
               Case "DGR_24PLAN":      oNodeKey = "DGR_H24Plan"
               Case "DGR_COPS":        oNodeKey = "DGR_CurrentOps"
               Case "DGR_LITH":        oNodeKey = "DGR_Lithology"
            
               Case "DGR_FLUORO":      oNodeKey = "DGR_Fluorescence"
               Case "DGR_FORM":        oNodeKey = "DGR_Formation"
               Case "DGR_SAMPLE":      oNodeKey = "DGR_Sample"
               Case "DGR_MUDLOG":      oNodeKey = "DGR_MudLog"
               Case "DGR_MWD":         oNodeKey = "DGR_MWD"
               Case "DGR_WLINE":       oNodeKey = "DGR_Wireline"
               Case "DGR_REMARK":      oNodeKey = "DGR_Remarks"
               Case "DGR_GAS":         oNodeKey = "DGR_GasSummary"
               Case "DGR_GASRNG":      oNodeKey = "DGR_GasSummaryRanged"
               Case "DGR_CALC":        oNodeKey = "DGR_Calcimetry"
               Case "DGR_CALCSM":      oNodeKey = "DGR_CalcSummary"
               Case "DGR_GEO":         oNodeKey = "DGR_Geologists"

               'Unit of Measure Objects
               Case "UNIT_CAT":        oNodeKey = "UNIT_Category"
               Case "UNIT_SEL":        oNodeKey = "UNIT_Selected"
            
               'LWD Objects
               Case "LWD_RUN":         oNodeKey = "LWD_RunData"
               Case "LWD_HOLE":        oNodeKey = "LWD_Hole"
               Case "LWD_DRILL":       oNodeKey = "LWD_Drilling"
               Case "LWD_BIT":         oNodeKey = "LWD_Bit"
               Case "LWD_MUDW":        oNodeKey = "LWD_MudWater"
               Case "LWD_MUDO":        oNodeKey = "LWD_MudOil"
               Case "LWD_TEL":         oNodeKey = "LWD_Telemetry"
               Case "LWD_TELBAT":      oNodeKey = "LWD_TelemetryBattery"
               Case "LWD_TOOL":        oNodeKey = "LWD_Tool"
               Case "LWD_ACQ":         oNodeKey = "LWD_Acquisition":
               Case "LWD_OPS":         oNodeKey = "LWD_Operations":
               Case "LWD_TIME":        oNodeKey = "LWD_TimeAnalysis":
            
               'Lesson Objects
               Case "LESN_FORM":       oNodeKey = "LESN_Formation"
               Case "LESN_CAT":        oNodeKey = "LESN_Category"
            
               'Formation Tops Objects
               Case "TOPS_HEAD":        oNodeKey = "TOP_Header"
               Case "TOPS_FORM":       oNodeKey = "TOP_Formations"
            
            End Select

            bShowHeading = False
            If Not IsNull(oRS.Fields("ShowHeading").Value) Then
               bShowHeading = (oRS.Fields("ShowHeading").Value <> 0)
            End If

            'See if already exist
            On Error Resume Next
            ReleaseObject tmpNode 'oNode
            Set tmpNode = tvwReport.Nodes(oNodeKey)
            If (tmpNode Is Nothing) Then
               On Error GoTo 0
            
               LoadReportObject sSectionID, oRS.Fields("SectionName").Value, oRS.Fields("WidthPct").Value, bShowHeading, oNodeKey
            
               If lThisLevel > lCurLevel Then
                  lCurLevel = lCurLevel + 1
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Do While lThisLevel < lCurLevel
                     If Not (oNode.Parent Is Nothing) Then
                        lCurLevel = lCurLevel - 1
                        Set oNode = oNode.Parent
                     Else
                        Exit Do
                     End If
                  Loop
                  If lThisLevel = 1 Then
                     Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
                  Else
                     Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
                  End If
               End If
            Else
               'whoops
               ReleaseObject tmpNode
            End If
            On Error GoTo 0
            'oNode.EnsureVisible
         
'         ElseIf Left$(oRS.Fields("ObjectType").Value, 9) = "PRIM_DATE" Then
'            stdFuncs.CReportObjects.Add oRS.Fields("SectionName").Value, oRS.Fields("WidthPct").Value, "Primary_Dates"
'            stdFuncs.CReportObjects("Primary_Dates").CLayers.Add "Layer1", "Layer1"
'            stdFuncs.CReportObjects("Primary_Dates").CLayers("Layer1").CComponents.Add "Column1", 50, "Column1"
'            stdFuncs.CReportObjects("Primary_Dates").CLayers("Layer1").CComponents.Add "Column2", 50, "Column2"
'
'            If lThisLevel > lCurLevel Then
'               lCurLevel = lCurLevel + 1
'               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, "Primary_Dates", oRS.Fields("SectionName").Value)
'            Else
'               Do While lThisLevel < lCurLevel
'                  lCurLevel = lCurLevel - 1
'                  Set oNode = oNode.Parent
'               Loop
'               Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, "Primary_Dates", oRS.Fields("SectionName").Value)
'            End If
'            oNode.EnsureVisible
         
         ElseIf Left$(oRS.Fields("ObjectType").Value, 6) = "HEADER" Then
            dtDateTime = Now
            
            'oNodeKey = "HEADER-" & CStr(oRS.Fields("Seq")) & "-"
            If oRS.Fields("ObjectType").Value = "HEADER-WSP" Then
               oNodeKey = "HEADER-WLSPL-" & CStr(oRS.Fields("Seq")) & "-"
            ElseIf oRS.Fields("ObjectType").Value = "HEADER-RSW" Then
               oNodeKey = "HEADER-RSWC-" & CStr(oRS.Fields("Seq")) & "-"
            ElseIf oRS.Fields("ObjectType").Value = "HEADER-COR" Then
               oNodeKey = "HEADER-CORE-" & CStr(oRS.Fields("Seq")) & "-"
            Else
               oNodeKey = oRS.Fields("ObjectType").Value & "-" & CStr(oRS.Fields("Seq")) & "-"
            End If
            oNodeKey = oNodeKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
            oNodeKey = oNodeKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
            
            'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
            'oNode.EnsureVisible
         ElseIf Left$(oRS.Fields("ObjectType").Value, 10) = "WELL_SKETC" Or Left$(oRS.Fields("ObjectType").Value, 10) = "WELL_TIMEV" Or Left$(oRS.Fields("ObjectType").Value, 10) = "WL_HORNER" Then
            sRptObjType = Left$(oRS.Fields("ObjectType").Value, 10)
            sSQL = "SELECT * FROM RPT_Figure "
            sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sSectionID)
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            dtDateTime = Now
            Select Case sRptObjType
                Case "WELL_SKETC": oNodeKey = "WELL_Sketch"
                Case "WELL_TIMEV": oNodeKey = "WELL_TimeVsDepth"
                Case "WL_HORNER": oNodeKey = "WL_Horner"
            End Select
            
            stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
               End If
            End If
         
         ElseIf Left$(oRS.Fields("ObjectType").Value, 6) = "FIGHDR" Then
            sSQL = "SELECT * FROM RPT_Figure "
            sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sSectionID)
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            If oObjectRS.State = adStateOpen Then
               If Not oObjectRS.EOF Then
                  'oObjectRS.Fields("Caption").Value
                  'oObjectRS.Fields("FileName").Value
               End If
            End If
         
            dtDateTime = Now
            
            oNodeKey = "FIGHDR-" & CStr(oRS.Fields("Seq")) & "-"
            
            oNodeKey = oNodeKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
            oNodeKey = oNodeKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
            
            stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, "Figure: " & oObjectRS.Fields("Caption").Value)
               End If
            End If
            'oNode.EnsureVisible
         ElseIf Left$(oRS.Fields("ObjectType").Value, 6) = "DOCHDR" Then
            sSQL = "SELECT * FROM RPT_Figure "
            sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sSectionID)
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            If oObjectRS.State = adStateOpen Then
               If Not oObjectRS.EOF Then
                  'oObjectRS.Fields("Caption").Value
                  'oObjectRS.Fields("FileName").Value
               End If
            End If
         
            dtDateTime = Now
            
            oNodeKey = "DOCHDR-" & CStr(oRS.Fields("Seq")) & "-"
            
            oNodeKey = oNodeKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
            oNodeKey = oNodeKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
            
            stdFuncs.CFiles.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Document: " & oObjectRS.Fields("Caption").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Document: " & oObjectRS.Fields("Caption").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, "Document: " & oObjectRS.Fields("Caption").Value)
               End If
            End If
         
         ElseIf Left$(oRS.Fields("ObjectType").Value, 5) = "BREAK" Or (Left$(oRS.Fields("ObjectType").Value, 9) = "DOCMARGIN") Then
            sSQL = "SELECT * FROM RPT_Section "
            sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sSectionID)
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            
            If oObjectRS.State = adStateOpen Then
               If Not oObjectRS.EOF Then
                  'oObjectRS.Fields("Caption").Value
                  'oObjectRS.Fields("FileName").Value
               End If
            End If
            
            If Left$(oRS.Fields("ObjectType").Value, 9) = "DOCMARGIN" Then
               oNodeKey = "DOCMARGIN"
            Else
               dtDateTime = Now
               
               oNodeKey = "BREAK-" & CStr(oRS.Fields("Seq")) & "-"
               
               oNodeKey = oNodeKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
               oNodeKey = oNodeKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
            End If
            
            On Error Resume Next
            bStartNewPage = False
            If Not IsNull(oObjectRS.Fields("StartNewPage").Value) Then
               bStartNewPage = (oObjectRS.Fields("StartNewPage").Value <> 0)
            Else
               bStartNewPage = False
            End If
            
            bOrientationLandscape = False
            If Not IsNull(oObjectRS.Fields("OrientationLandscape").Value) Then
               bOrientationLandscape = (oObjectRS.Fields("OrientationLandscape").Value <> 0)
            Else
               bOrientationLandscape = False
            End If
            
            On Error GoTo 0
            
            If Left$(oRS.Fields("ObjectType").Value, 9) = "DOCMARGIN" Then
               Set oSection = stdFuncs.CSections("DOCMARGIN")
               oSection.StartNewPage = bStartNewPage
               oSection.OrientationLandscape = bOrientationLandscape
            Else
               Set oSection = stdFuncs.CSections.Add(oRS.Fields("SectionName").Value, bStartNewPage, bOrientationLandscape, oNodeKey)
            End If
            
            If Not IsNull(oObjectRS.Fields("Unit").Value) Then
               oSection.Unit = oObjectRS.Fields("Unit").Value
            End If
            If Not IsNull(oObjectRS.Fields("MarginTop").Value) Then
               oSection.MarginTop = oObjectRS.Fields("MarginTop").Value
            End If
            If Not IsNull(oObjectRS.Fields("MarginLeft").Value) Then
               oSection.MarginLeft = oObjectRS.Fields("MarginLeft").Value
            End If
            If Not IsNull(oObjectRS.Fields("MarginBottom").Value) Then
               oSection.MarginBottom = oObjectRS.Fields("MarginBottom").Value
            End If
            If Not IsNull(oObjectRS.Fields("MarginRight").Value) Then
               oSection.MarginRight = oObjectRS.Fields("MarginRight").Value
            End If
            
            If Left$(oRS.Fields("ObjectType").Value, 9) <> "DOCMARGIN" Then
               If lThisLevel > lCurLevel Then
                  lCurLevel = lCurLevel + 1
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "{break}")
               Else
                  Do While lThisLevel < lCurLevel
                     lCurLevel = lCurLevel - 1
                     Set oNode = oNode.Parent
                  Loop
                  If oNode.Key = "DOCROOT" Then
                     Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "{break}")
                  Else
                     Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, "{break}")
                  End If
               End If
            End If
            
         ElseIf oRS.Fields("ObjectType").Value = "OPERATOR" Then
            oNodeKey = "Operator"
            
            'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
         
         ElseIf oRS.Fields("ObjectType").Value = "REP_TITLE" Then
            oNodeKey = "ReportTitle"
            
            'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
         
         ElseIf oRS.Fields("ObjectType").Value = "WELL_NAME" Then
            oNodeKey = "WellName"
            
            'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
               End If
            End If
         
         ElseIf oRS.Fields("ObjectType").Value = "TEXTHDR" Then
            oNodeKey = ""
            sSQL = "SELECT * FROM RPT_Text "
            sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sSectionID)
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            
            If oObjectRS.State = adStateOpen Then
               If Not oObjectRS.EOF Then
                  If oObjectRS.Fields("ReportText").Value = "{SAMPLE}" Then
                     oNodeKey = "WLSPL_Header"
                  Else
                     dtDateTime = Now
                     
                     oNodeKey = "TEXTHDR-" & CStr(oRS.Fields("Seq")) & "-"
                     
                     oNodeKey = oNodeKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
                     oNodeKey = oNodeKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
                  End If
                  stdFuncs.CTexts.Add oObjectRS.Fields("Caption").Value & "", oObjectRS.Fields("ReportText").Value & "", oNodeKey
                  
                  'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
                  If lThisLevel > lCurLevel Then
                     lCurLevel = lCurLevel + 1
                     Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
                  Else
                     Do While lThisLevel < lCurLevel
                        lCurLevel = lCurLevel - 1
                        Set oNode = oNode.Parent
                     Loop
                     If oNode.Key = "DOCROOT" Then
                        Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, oRS.Fields("SectionName").Value)
                     Else
                        Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, oRS.Fields("SectionName").Value)
                     End If
                  End If
               End If
            End If
            
         ElseIf oRS.Fields("ObjectType").Value = "REX_ITEM" Then
           If g_AllowREXAccess Then
             oNodeKey = oRS.Fields("SectionName").Value '"ReportTitle"
             Dim oREX As Object
             Set oREX = InstantiateREXObject(g_ConnectionString, g_UserID, g_UnitStr, g_HoleID)
          
             Dim objTemplate As Object
             Dim objTemplateManager As PDSIQry.TemplateManagerInterface ' Object
             
             Set objTemplateManager = oREX.GetTemplateManager
                          
             On Error Resume Next
             Set objTemplate = objTemplateManager.GetTemplateByID(Mid$(oNodeKey, 5))
             On Error GoTo err_handler
             
             Dim sCaption As String
             
             If objTemplate Is Nothing Then
               sCaption = "REX: MISSING TEMPLATE ITEM ID: " & Mid$(oNodeKey, 5)
               AddBrokenTemplateToList (Mid$(oNodeKey, 5))
             Else
               sCaption = "REX: " & objTemplate.CustomName
             End If
             
             If lThisLevel > lCurLevel Then
              lCurLevel = lCurLevel + 1
              Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, sCaption)
             Else
               Do While lThisLevel < lCurLevel
                lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
                Loop
                If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, sCaption)
                Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, sCaption)
                End If
              End If
              stdFuncs.CREX.Add oNodeKey, oNodeKey
              Set objTemplate = Nothing
            Else
              MsgBox "Insufficient Permission to Access REX Module. REX template object not loaded.", vbCritical
            End If

         ElseIf oRS.Fields("ObjectType").Value = "DISC_ITEM" Then
            oNodeKey = oRS.Fields("SectionName").Value '"ReportTitle"
            
            'stdFuncs.CFigures.Add oObjectRS.Fields("FileName").Value, oObjectRS.Fields("Caption").Value, oNodeKey
            If lThisLevel > lCurLevel Then
               lCurLevel = lCurLevel + 1
               Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Discussion") 'oRS.Fields("SectionName").Value)
            Else
               Do While lThisLevel < lCurLevel
                  lCurLevel = lCurLevel - 1
                  Set oNode = oNode.Parent
               Loop
               If oNode.Key = "DOCROOT" Then
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, oNodeKey, "Discussion") 'oRS.Fields("SectionName").Value)
               Else
                  Set oNode = tvwReport.Nodes.Add(oNode, tvwLast, oNodeKey, "Discussion") 'oRS.Fields("SectionName").Value)
               End If
            End If
            On Error GoTo EndDiscussName
            
            'oNode.Text = "Get FROM DB"
            sSQL = "SELECT DisName FROM LU_Discuss "
            sSQL = sSQL & " WHERE DisTypeID=" & SqlChar(Mid$(oNodeKey, 6))
            Set oObjectRS = New ADODB.Recordset
            oObjectRS.CursorLocation = adUseClient
            RWEB_Open
            oObjectRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set oObjectRS.ActiveConnection = Nothing
            RWEB_Close
            If oObjectRS.State = adStateOpen Then
               If Not oObjectRS.EOF Then
                  If Not IsNull(oObjectRS.Fields("DisName").Value) Then
                     oNode.Text = oObjectRS.Fields("DisName").Value
                  End If
               End If
            End If
EndDiscussName:
            On Error GoTo err_handler
         Else
            oNodeKey = ""
         End If
         
         If oNodeKey <> "" Then
            If lCurLevel = 1 Then
               oNode.EnsureVisible
            End If
         
            'Add Pics
            If Left$(oNode.Key, 7) = "HEADER-" Then
               oNode.Image = "imgHeader"
            ElseIf Left$(oNode.Key, 6) = "BREAK-" Then
               oNode.Image = "imgBreak"
            ElseIf Left$(oNode.Key, 7) = "FIGHDR-" Or oNode.Key = "WELL_Sketch" Or oNode.Key = "WELL_TimeVsDepth" Or oNode.Key = "WL_Horner" Then
               oNode.Image = "imgPicture"
            ElseIf Left$(oNode.Key, 7) = "DOCHDR-" Then
               oNode.Image = "imgText"
            ElseIf oNode.Key = "Table_Of_Contents" Then
               oNode.Image = "imgTableContents"
            ElseIf oNode.Key = "Table_Of_Figures" Then
               oNode.Image = "imgTableContents"
            ElseIf Left$(oNode.Key, 5) = "DISC_" Then
               oNode.Image = "imgScroll"
            ElseIf Left$(oNode.Key, 4) = "REX-" Then
               oNode.Image = "imgREX"
            Else
               If oNode.Key <> "DOCROOT" Then
                  oNode.Image = "imgData"
               End If
            End If
            'update image for rex missing
            If Left$(oNode.Text, 12) = "REX: MISSING" Then
               oNode.Image = "imgREXMissing"
            End If
         
            'Remove from available
            sTempKey = oNode.Key
            If Left$(sTempKey, 7) = "HEADER-" Then
               sTempKey = Mid$(sTempKey, 8)
               If InStr(1, sTempKey, "-") <> 0 Then
                  sTempKey = Left$(sTempKey, InStr(1, sTempKey, "-") - 1)
                  If sTempKey = "DIS" Then sTempKey = "DISC"
                  If sTempKey = "COR" Then sTempKey = "CORE"
                  If sTempKey = "WSP" Then sTempKey = "WLSPL"
                  If sTempKey = "RSW" Then sTempKey = "RSWC"
                  If sTempKey = "UNT" Then sTempKey = "UNIT"
                  If sTempKey = "WEL" Then sTempKey = "WELL"
                  If sTempKey = "LES" Then sTempKey = "LESN"
                  If sTempKey = "SUM" Then sTempKey = "SUM"
               End If
               sTempKey = "HDR_" & sTempKey
            End If
            On Error Resume Next
            tvwSections.Nodes(sTempKey).ForeColor = vbGrayText
            On Error GoTo err_handler
         End If
         
         DoEvents
         oRS.MoveNext
      Loop
   End If
   
   g_SavedTemplateName = oNode.Text
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   ReleaseObject oRSSection
   ReleaseObject oObjectRS
   RWEB_Close

   bChangesMade = False
   
   Screen.MousePointer = vbDefault
   Exit Sub

err_handler:
   Resume exit_sub
End Sub
Private Sub AddBrokenTemplateToList(brokenTemplateID As String)
    ReDim Preserve brokenTemplate(UBound(brokenTemplate) + 1)
    brokenTemplate(UBound(brokenTemplate)) = "REX-" & brokenTemplateID
End Sub
Sub SaveReportObject(ByVal sTemplateID As String, ByVal sRepObjKey As String, ByVal sRptObjType As String, ByVal lLevel As Long, ByVal lSequence As Long)
Dim oLayer As PDSIReport.CLayer
Dim oComponent As PDSIReport.CComponent
Dim iLayer As Long
Dim iComponent As Long
Dim sObjectID As String
Dim sLayerID As String
Dim sComponentID As String
Dim sSQL As String

   On Error GoTo err_handler
   
   sObjectID = CreateGUID
   sSQL = "INSERT INTO RPT_Object (ObjectID,TemplateID,SectionName,ObjectType,ObjectLevel,Seq,WidthPct,ShowHeading) "
   sSQL = sSQL & " VALUES ("
   sSQL = sSQL & SqlGUID(sObjectID)
   sSQL = sSQL & "," & SqlGUID(sTemplateID)
   sSQL = sSQL & "," & SqlChar(stdFuncs.CReportObjects(sRepObjKey).HeadingCaption)
   sSQL = sSQL & "," & SqlChar(sRptObjType)
   sSQL = sSQL & "," & lLevel
   sSQL = sSQL & "," & lSequence
   sSQL = sSQL & "," & stdFuncs.CReportObjects(sRepObjKey).WidthPct
   If stdFuncs.CReportObjects(sRepObjKey).ShowHeading Then
      sSQL = sSQL & ",1"
   Else
      sSQL = sSQL & ",0"
   End If
   sSQL = sSQL & ")"
   g_Conn.Execute sSQL
               
   iLayer = 0
   For Each oLayer In stdFuncs.CReportObjects(sRepObjKey).CLayers
      iLayer = iLayer + 1
      
      sLayerID = CreateGUID
      sSQL = "INSERT INTO RPT_Layer (LayerID,ObjectID,LayerName,Seq) "
      sSQL = sSQL & " VALUES ("
      sSQL = sSQL & SqlGUID(sLayerID)
      sSQL = sSQL & "," & SqlGUID(sObjectID)
      sSQL = sSQL & "," & SqlChar(oLayer.LayerName)
      sSQL = sSQL & "," & iLayer
      sSQL = sSQL & ")"
      g_Conn.Execute sSQL
   
      iComponent = 0
      For Each oComponent In oLayer.CComponents
         iComponent = iComponent + 1
      
         sComponentID = CreateGUID
         sSQL = "INSERT INTO RPT_Component (ComponentID,LayerID,ComponentNameID,ComponentName,WidthPct,Seq) "
         sSQL = sSQL & " VALUES ("
         sSQL = sSQL & SqlGUID(sComponentID)
         sSQL = sSQL & "," & SqlGUID(sLayerID)
         sSQL = sSQL & "," & SqlChar(oComponent.Key)
         sSQL = sSQL & "," & SqlChar(oComponent.ComponentName)
         sSQL = sSQL & "," & oComponent.WidthPct
         sSQL = sSQL & "," & iComponent
         sSQL = sSQL & ")"
         g_Conn.Execute sSQL
      Next
   Next

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Unexpected error: " & Err.number & vbCrLf & vbCrLf & Err.Description
   Resume exit_sub
   Resume
End Sub


Sub LoadReportObject(ByVal sObjectID, ByVal sHeading As String, ByVal lWidthPct As Long, ByVal bShowHeading As Boolean, ByVal sKey As String)
Dim oLayerRS As ADODB.Recordset
Dim oCompRS As ADODB.Recordset
Dim sSQL As String
Dim oRptObject As PDSIReport.CReportObject
Dim oLayer As PDSIReport.CLayer
Dim iLayer As Long
Dim oComponent As CComponent

   On Error GoTo err_handler
   
   Set oRptObject = stdFuncs.CReportObjects.Add(sHeading, lWidthPct, bShowHeading, sKey)

   sSQL = "SELECT * FROM RPT_Layer "
   sSQL = sSQL & " WHERE ObjectID=" & SqlChar(sObjectID)
   sSQL = sSQL & " ORDER BY Seq "
   Set oLayerRS = New ADODB.Recordset
   oLayerRS.CursorLocation = adUseClient
   RWEB_Open
   oLayerRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oLayerRS.ActiveConnection = Nothing
   RWEB_Close
   
   iLayer = 0
   If oLayerRS.State = adStateOpen Then
      Do While Not oLayerRS.EOF
         iLayer = iLayer + 1
         Set oLayer = oRptObject.CLayers.Add(oLayerRS.Fields("LayerName").Value, sKey:=oLayerRS.Fields("LayerName").Value)
         oLayer.LayerName = Replace(oLayer.LayerName, "TVDSS", "TVD" & g_ElevationCode)
         oLayer.LayerName = Replace(oLayer.LayerName, "TVDxx", "TVD" & g_ElevationCode)
         Select Case sKey
            Case "Wireline_Logging_Temperature_Summary":
               Select Case iLayer
                  Case 1: oLayer.DesignHeight = 1
                  Case 2: oLayer.DesignHeight = 2
                  Case 3: oLayer.DesignHeight = 5
               End Select
               
            Case "Sidewall_Core_Shot_Summary":
               Select Case iLayer
                  Case 1: oLayer.DesignHeight = 1
                  Case 2: oLayer.DesignHeight = 5
               End Select
               
            Case "Rotary_Coring_Summary":
               Select Case iLayer
                  Case 1: oLayer.DesignHeight = 1
                  Case 2: oLayer.DesignHeight = 5
               End Select
               
         End Select
         
         sSQL = "SELECT * FROM RPT_Component "
         sSQL = sSQL & " WHERE LayerID=" & SqlChar(oLayerRS.Fields("LayerID").Value)
         sSQL = sSQL & " ORDER BY Seq "
         Set oCompRS = New ADODB.Recordset
         oCompRS.CursorLocation = adUseClient
         RWEB_Open
         oCompRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set oCompRS.ActiveConnection = Nothing
         RWEB_Close
         
         If oCompRS.State = adStateOpen Then
            Do While Not oCompRS.EOF
               Set oComponent = oLayer.CComponents.Add(oCompRS.Fields("ComponentName").Value, oCompRS.Fields("WidthPct").Value, oCompRS.Fields("ComponentNameID").Value)
               oComponent.ComponentName = Replace(oComponent.ComponentName, "TVDSS", "TVD" & g_ElevationCode)
               oComponent.ComponentName = Replace(oComponent.ComponentName, "TVDxx", "TVD" & g_ElevationCode)
               
               oCompRS.MoveNext
            Loop
         End If
         
         oLayerRS.MoveNext
      Loop
   End If

exit_sub:
   ReleaseObject oLayer
   ReleaseObject oRptObject
   ReleaseObject oCompRS
   ReleaseObject oLayerRS
   RWEB_Close
   Exit Sub

err_handler:
   GoTo exit_sub
End Sub


Private Sub AddWirelineParams()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Wireline")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
      sSQL = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, Date_End"
      sSQL = sSQL & " FROM Wireline_Header_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " ORDER BY Dates, Suite"

      RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Wireline"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Wireline")
   oNode.Expanded = True
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         
         Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("WHAuto").Value, "Suite " & oRS.Fields("Suite").Value)
         
         oRS.MoveNext
      Loop
   End If
   
   'If ListView1.ListItems.Count > 0 Then
   '   ListView1.ListItems(1).Selected = True
   '   OKButton.Enabled = True
   'Else
   '   OKButton.Enabled = False
   'End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   Resume exit_sub
End Sub


Private Sub AddWirelinePressureParams()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Wireline Pressure")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
      sSQL = "SELECT Wireline_Header_Table.WHAuto, HoleID, [Dates],  Suite, " 'Depth_Ref, Date_Start, Date_End"
      sSQL = sSQL & " Wireline_Run_Table.WRAuto, Run_Number, Tool_String, "
      sSQL = sSQL & " (SELECT COUNT(*) FROM Wireline_Pressure_Data_Table"
      sSQL = sSQL & " WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " ) NumPressures"
      sSQL = sSQL & " FROM Wireline_Header_Table, Wireline_Run_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
      sSQL = sSQL & " ORDER BY Dates, Suite, Wireline_Run_Table.Seq"

      RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Wireline Pressure"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Wireline Pressure")
   oNode.Expanded = True
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         
         If Not IsNull(oRS.Fields("NumPressures").Value) Then
            If oRS.Fields("NumPressures").Value > 0 Then
               Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("WRAuto").Value, "Suite " & oRS.Fields("Suite").Value & " / Run " & oRS.Fields("Run_Number").Value)
            End If
         End If
         oRS.MoveNext
      Loop
   End If
   
   'If ListView1.ListItems.Count > 0 Then
   '   ListView1.ListItems(1).Selected = True
   '   OKButton.Enabled = True
   'Else
   '   OKButton.Enabled = False
   'End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub AddSidewallCoreParams()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Sidewall Core")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
      sSQL = "SELECT Wireline_Header_Table.WHAuto, HoleID, [Dates],  Suite, " 'Depth_Ref, Date_Start, Date_End"
      sSQL = sSQL & " Wireline_Run_Table.WRAuto, Run_Number, Tool_String, "
      sSQL = sSQL & " (SELECT COUNT(Shot_Number) FROM SWC_Shot_Table"
      sSQL = sSQL & " WHERE SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " ) NumShots"
      sSQL = sSQL & " FROM Wireline_Header_Table, Wireline_Run_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
      sSQL = sSQL & " ORDER BY Dates, Suite, Wireline_Run_Table.Seq"

      RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Sidewall Core"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Sidewall Core")
   oNode.Expanded = True
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         
         If Not IsNull(oRS.Fields("NumShots").Value) Then
            If oRS.Fields("NumShots").Value > 0 Then
               Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("WRAuto").Value, "Suite " & oRS.Fields("Suite").Value & " / Run " & oRS.Fields("Run_Number").Value)
            End If
         End If
         oRS.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub AddRotarySidewallCoreParams()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Rotary Sidewall Core")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
      sSQL = "SELECT Wireline_Header_Table.WHAuto, HoleID, [Dates],  Suite, " 'Depth_Ref, Date_Start, Date_End"
      sSQL = sSQL & " Wireline_Run_Table.WRAuto, Run_Number, Tool_String, "
      sSQL = sSQL & " (SELECT COUNT(*) FROM tblMcores"
      sSQL = sSQL & " WHERE tblMcores.WRAuto = Wireline_Run_Table.WRAuto"
      sSQL = sSQL & " ) NumCores"
      sSQL = sSQL & " FROM Wireline_Header_Table, Wireline_Run_Table "
      sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
      sSQL = sSQL & " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
      sSQL = sSQL & " ORDER BY Dates, Suite, Wireline_Run_Table.Seq"

      RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Rotary Sidewall Core"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Rotary Sidewall Core")
   oNode.Expanded = True
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         
         If Not IsNull(oRS.Fields("NumCores").Value) Then
            If oRS.Fields("NumCores").Value > 0 Then
               Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("WRAuto").Value, "Suite " & oRS.Fields("Suite").Value & " / Run " & oRS.Fields("Run_Number").Value)
            End If
         End If
         oRS.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub AddCoringParams()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Coring")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   sSQL = " SELECT CHAuto, Core_Number "
   sSQL = sSQL & " FROM Core_Header_Table "
   sSQL = sSQL & " WHERE HoleID=" & SqlChar(g_HoleID)
   sSQL = sSQL & " ORDER BY Core_Number"

   RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Coring"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Coring")
   oNode.Expanded = True
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("CHAuto").Value, "Core " & oRS.Fields("Core_Number").Value)
         oRS.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub AddParamsDGR()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim sTbl As String
Dim sFld As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("Morning Report")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   
   On Error GoTo err_handler
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT MRAuto, Report_Date, Report_Number, Midnight_Depth, Six_am_Depth, MRAuto"
   sSQL = sSQL & " FROM Morning_Report_Table"
   sSQL = sSQL & " WHERE HoleId = " & SqlChar(g_HoleID)
   sSQL = sSQL & " ORDER BY Report_Number"

   RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "Morning Report"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "Morning Report")
   oNode.Expanded = True
   
   sTbl = "Morning_Report_Table"
   sFld = "Midnight_Depth"
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         sTxt = ""
         If Not IsNull(oRS.Fields("Report_Date").Value) Then
            sTxt = Format(oRS.Fields("Report_Date").Value, "dd-Mmm-yyyy")
         End If
         
         If Not IsNull(oRS.Fields("Report_Number").Value) Then
            sTxt = sTxt & " #" & oRS.Fields("Report_Number").Value
         End If
         
         'Midnight_Depth
         If Not IsNull(oRS.Fields(sFld).Value) Then
            sTxt = sTxt & " @ " & Format(cu.getX(sTbl, sFld, oRS.Fields(sFld).Value), "0.0") & cu.Label
         End If
         
         Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("MRAuto").Value, sTxt)
         oRS.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub AddParamsLWD()
Dim oRS As ADODB.Recordset
Dim sSQL As String

Dim oNode As MSComctlLib.Node
Dim sKey As String
Dim sTxt As String
Dim cu As PDSIUOM.uom
Dim sTbl As String
Dim sFld As String

   On Error Resume Next
   Set oNode = tvwParams.Nodes("LWD")
   If Not (oNode Is Nothing) Then
      GoTo exit_sub
   End If
   On Error GoTo err_handler
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   sSQL = "SELECT LWDHeader_ID, RunNo,ServiceDate, ToolString_Desc "
   sSQL = sSQL & " FROM LWD_Header"
   sSQL = sSQL & " WHERE Hole_ID = " & SqlChar(g_HoleID)
   sSQL = sSQL & " ORDER BY RunNo"

   RWEB_Open

   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   sKey = "LWD"
   Set oNode = tvwParams.Nodes.Add(, , sKey, "LWD")
   oNode.Expanded = True
   
   sTbl = "LWD_Header"
   sFld = "Midnight_Depth"
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         sTxt = ""
         If Not IsNull(oRS.Fields("RunNo").Value) Then
            sTxt = "Run #" & oRS.Fields("RunNo").Value
         End If
         If Not IsNull(oRS.Fields("ServiceDate").Value) Then
            sTxt = sTxt & "  " & Format$(oRS.Fields("ServiceDate").Value, "dd-Mmm-yyyy")
         End If
         
         If Not IsNull(oRS.Fields("ToolString_Desc").Value) Then
            sTxt = sTxt & "  " & oRS.Fields("ToolString_Desc").Value
         End If
         
         Set oNode = tvwParams.Nodes.Add(sKey, tvwChild, oRS.Fields("LWDHeader_ID").Value, sTxt)
         oRS.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject oNode
   ReleaseObject oRS
   RWEB_Close
   Exit Sub

err_handler:
   
   If Err.number <> 35602 Then   'Check for unique
      MsgBox Err.Description
   End If
   Resume exit_sub
End Sub


Private Sub tvwSections_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub tvwSections_DblClick()
Dim oItem As MSComctlLib.Node
Dim oNode As MSComctlLib.Node
Dim oLayer As PDSIReport.CLayer

Dim oCurNode As MSComctlLib.Node
Dim oParent As MSComctlLib.Node

Dim dtDateTime As Date
Dim sKey As String

Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim lWidCol13 As Long, lWidCol14 As Long, lWidCol15 As Long, lWidCol16 As Long, lWidCol17 As Long, lWidCol18 As Long
Dim lWidCol19 As Long
Dim sItemText As String
Dim sItemKey As String

   If (tvwSections.SelectedItem Is Nothing) Then
      Exit Sub
   End If
   
   Set oItem = tvwSections.SelectedItem
   
   If oItem.ForeColor = vbGrayText Then
      Exit Sub
   End If
   
   oItem.Expanded = True
   
   'If oItem.Children <> 0 Then
   '   Set oParent = oItem
   'Else
   '   Set oParent = Nothing
   'End If
   
'For Each oItem In lvwSections.ListItems
   On Error GoTo err_handler
   Set oCurNode = tvwReport.SelectedItem
 
 Do While Not (oItem Is Nothing)
 
   If Left$(oItem.Key, 3) = "WL_" Or (oItem.Key = "HDR_WL") Then
      AddWirelineParams
   ElseIf Left$(oItem.Key, 4) = "SWC_" Or (oItem.Key = "HDR_SWC") Then
      AddSidewallCoreParams
   ElseIf Left$(oItem.Key, 4) = "WLP_" Or (oItem.Key = "HDR_WLP") Or (Left$(oItem.Key, 6) = "WLSPL_") Or (oItem.Key = "HDR_WLSPL") Then
      AddWirelinePressureParams
   ElseIf Left$(oItem.Key, 5) = "RSWC_" Or (oItem.Key = "HDR_RSWC") Then
      AddRotarySidewallCoreParams
   ElseIf Left$(oItem.Key, 5) = "CORE_" Or (oItem.Key = "HDR_CORE") Then
      AddCoringParams
   ElseIf Left$(oItem.Key, 4) = "DGR_" Or (oItem.Key = "HDR_DGR") Then
      AddParamsDGR
   ElseIf Left$(oItem.Key, 4) = "LWD_" Or (oItem.Key = "HDR_LWD") Then
      If oItem.Key <> "LWD_Summary" Then
         AddParamsLWD
      End If
   End If
   
 'If oItem.Selected Then
   'Set oItem = lvwSections.SelectedItem
   'oItem.EnsureVisible
   
   'On Error GoTo err_handler
   'Set oCurNode = tvwReport.SelectedItem
   
   On Error Resume Next
   Set oNode = Nothing
   
   
   
   If Not (oCurNode Is Nothing) Then
      If oCurNode.Key = "DOCROOT" Then
         Set oNode = tvwReport.Nodes.Add(oCurNode, tvwChild, oItem.Key, oItem.Text)
      Else
         If Not (oParent Is Nothing) Then
            Set oNode = tvwReport.Nodes.Add(oParent, tvwChild, oItem.Key, oItem.Text)
         Else
            Set oNode = tvwReport.Nodes.Add(oCurNode, tvwNext, oItem.Key, oItem.Text)
         End If
      End If
   Else
      Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oItem.Key, oItem.Text)
   End If
   
   If oItem.Key = "WELL_Sketch" Then oNode.Text = "Figure :" & oItem.Text
   If oItem.Key = "WELL_TimeVsDepth" Then oNode.Text = "Figure :" & oItem.Text
   If oItem.Key = "WL_Horner" Then oNode.Text = "Figure :" & oItem.Text
   
   
   If oNode Is Nothing Then
      'GoTo TryNextOne
   Else
      oNode.EnsureVisible
      'oNode.Selected = True
      If Left$(oNode.Key, 5) = "DISC_" Then
         oNode.Image = "imgScroll"
      ElseIf Left$(oNode.Key, 4) = "HDR_" Then
         oNode.Image = "imgHeader"
      ElseIf oNode.Key = "Table_Of_Contents" Then
         oNode.Image = "imgTableContents"
      ElseIf oNode.Key = "Table_Of_Figures" Then
         oNode.Image = "imgTableContents"
      ElseIf (oNode.Key = "WELL_Sketch") Or (oNode.Key = "WELL_TimeVsDepth") Or (oNode.Key = "WL_Horner") Then
        oNode.Image = "imgPicture"
      Else
         oNode.Image = "imgData"
      End If
   End If
   Set oCurNode = oNode
   'If UCase(oItem.Key) = "HDR_WL" Then
   '   dtDateTime = Now
   '
   '   sKey = "HEADER-WL-"
   '
   '   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   '   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   '   oNode.Key = sKey
   'End If
   
   If StrComp(Left$(oItem.Key, 4), "HDR_") = 0 Then
      dtDateTime = Now
   
      sKey = "HEADER-" & Mid$(oItem.Key, 5) & "-"
   
      sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
      sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
      oNode.Key = sKey
   End If
   
   On Error GoTo err_handler
   
   oNode.EnsureVisible
   
   If UCase(oItem.Key) = "TITLE" Then
      'MsgBox ""
      
      Set oNode = tvwReport.Nodes.Add(oNode, tvwChild, "Operator", "Operator")
      oNode.Image = "imgData"

      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, "ReportTitle", "Report Title")
      oNode.Image = "imgData"
      
      'Title Report Logo
      dtDateTime = Now
      sKey = "FIGHDR-"
      sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
      sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
      stdFuncs.CFigures.Add "", "Report Logo", sKey
      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, sKey, "Figure: Report Logo")
      oNode.Image = "imgPicture"
      oNode.EnsureVisible
      
      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, "WellName", "Well Name")
      oNode.Image = "imgData"
      
      'Report Date
      dtDateTime = Now
      sKey = "TEXTHDR-Date"
      sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
      sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, sKey, "Report Date")
      stdFuncs.CTexts.Add "Report Date", "{DATE}", sKey
      oNode.Image = "imgData"
      
      'Prepared By
      dtDateTime = Now
      sKey = "TEXTHDR-Prep"
      sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
      sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, sKey, "Prepared By")
      stdFuncs.CTexts.Add "Prepared By", "", sKey
      oNode.Image = "imgData"
      
      'Title section break
'      dtDateTime = Now
'      sKey = "BREAK-"
'      sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
'      sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
'      stdFuncs.CSections.Add "Title break", True, False, sKey
'      Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, sKey, "{break}")
'      oNode.EnsureVisible
      
      On Error GoTo 0

   End If
   
   If oItem.Key = "WELL_Sketch" Then
      sKey = "WELL_Sketch"
      stdFuncs.CFigures.Add "", "Well Sketch", sKey
   ElseIf oItem.Key = "WELL_TimeVsDepth" Then
      sKey = "WELL_TimeVsDepth"
      stdFuncs.CFigures.Add "", "Time Vs Depth", sKey
   ElseIf oItem.Key = "WL_Horner" Then
      sKey = "WL_Horner"
      stdFuncs.CFigures.Add "", "Horner", sKey
   End If
   
   sItemText = oItem.Text
   sItemKey = oItem.Key
   
   If oItem.Key = "Location_Details" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Latitude / Seismic", 1, "Layer1")
      oLayer.CComponents.Add "Latitude Caption", 20, "Column1"
      oLayer.CComponents.Add "Latitude", 25, "Column2"
      oLayer.CComponents.Add "Seismic Caption", 20, "Column3"
      oLayer.CComponents.Add "Seismic", 35, "Column4"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Longitude / Rig", 1, "Layer2")
      oLayer.CComponents.Add "Longitude Caption", 20, "Column1"
      oLayer.CComponents.Add "Longitude", 25, "Column2"
      oLayer.CComponents.Add "Rig Caption", 20, "Column3"
      oLayer.CComponents.Add "Rig", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Easting / Perm. Datum", 1, "Layer3")
      oLayer.CComponents.Add "UTM Easting Caption", 20, "Column1"
      oLayer.CComponents.Add "UTE Easting", 25, "Column2"
      oLayer.CComponents.Add "Permanent Datum Caption", 20, "Column3"
      oLayer.CComponents.Add "Permanent Datum", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Northing / RT", 1, "Layer4")
      oLayer.CComponents.Add "UTM Northing Caption", 20, "Column1"
      oLayer.CComponents.Add "UTE Northing", 25, "Column2"
      oLayer.CComponents.Add "Rig RT to Datum Caption", 20, "Column3"
      oLayer.CComponents.Add "Rig RT to Datum", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Zone / Elevation", 1, "Layer5")
      oLayer.CComponents.Add "UTM Zone Caption", 20, "Column1"
      oLayer.CComponents.Add "UTE Zone", 25, "Column2"
      oLayer.CComponents.Add "GL Elevation Caption", 20, "Column3"
      oLayer.CComponents.Add "GL Elevation", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Geodetic Datum / Water Depth", 1, "Layer6")
      oLayer.CComponents.Add "Geodetic Datum Caption", 20, "Column1"
      oLayer.CComponents.Add "Geodetic Datum", 25, "Column2"
      oLayer.CComponents.Add "Water Depth Caption", 20, "Column3"
      oLayer.CComponents.Add "Water Depth", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Ellipsoid", 1, "Layer7")
      oLayer.CComponents.Add "Geodetic Ellipsoid Caption", 20, "Column1"
      oLayer.CComponents.Add "Geodetic Ellipsoid", 25, "Column2"
      oLayer.CComponents.Add "Not used", 55, "Column3"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Permit", 1, "Layer8")
      oLayer.CComponents.Add "Permit Caption", 20, "Column1"
      oLayer.CComponents.Add "Permit Ellipsoid", 25, "Column2"
      oLayer.CComponents.Add "Not used", 55, "Column3"
      
   ElseIf oItem.Key = "Participating_Interests" Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Participating Interests", 1, "Layer1")
      'stdFuncs.CReportObjects("Participating_Interests").CLayers("Layer1").CComponents.Add "Joint Venture Partner", 60, "JVP"
      'stdFuncs.CReportObjects("Participating_Interests").CLayers("Layer1").CComponents.Add "Interest %", 40, "Pct"
      oLayer.CComponents.Add "Joint Venture Partner", 54, "Column1"
      oLayer.CComponents.Add "Block Interest %", 23, "Column2"
      oLayer.CComponents.Add "Participating Interest %", 23, "Column3"
   
   ElseIf oItem.Key = "Primary_Dates" Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("On Contract", 1, "Layer1")
      oLayer.CComponents.Add "Date Rig On Contract Caption", 50, "Column1"
      oLayer.CComponents.Add "Date Rig On Contract", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("On Location", 1, "Layer2")
      oLayer.CComponents.Add "Date Rig On Location Caption", 50, "Column1"
      oLayer.CComponents.Add "Date Rig On Location", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Released", 1, "Layer3")
      oLayer.CComponents.Add "Date Rig Released Caption", 50, "Column1"
      oLayer.CComponents.Add "Date Rig Released", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Off Location", 1, "Layer4")
      oLayer.CComponents.Add "Date Rig Off Contract Caption", 50, "Column1"
      oLayer.CComponents.Add "Date Rig Off Contract", 50, "Column2"
      
   ElseIf oItem.Key = "Well_Section_Dates" Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Well Section Dates", 1, "Layer1")
      oLayer.CComponents.Add "Spud Date / Kick Off Date and Time", 50, "Column1"
      oLayer.CComponents.Add "Date / Time TD Reached", 50, "Column2"
   
   ElseIf oItem.Key = "Well_Status" Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Current Status", 1, "Layer1")
      oLayer.CComponents.Add "Current Status Caption", 32, "Column1"
      oLayer.CComponents.Add "Current Status", 68, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Pre-Drill TD", 1, "Layer2")
      oLayer.CComponents.Add "Pre-Drill TD Caption", 32, "Column1"
      oLayer.CComponents.Add "Pre-Drill TD", 68, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Post-Drill TD", 1, "Layer3")
      oLayer.CComponents.Add "Post-Drill TD Caption", 32, "Column1"
      oLayer.CComponents.Add "Post-Drill TD", 68, "Column2"
   
      'Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Logger's TD", 1, "Layer4")
      'oLayer.CComponents.Add "Logger's TD Caption", 32, "Column1"
      'oLayer.CComponents.Add "Logger's TD", 68, "Column2"
   
   ElseIf (oItem.Key = "Casing_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Casing Summary", 1, "Layer1")
      oLayer.CComponents.Add "Casing String", 40, "Column1"
      oLayer.CComponents.Add "MDRT", 30, "Column2"
      oLayer.CComponents.Add "TVDRT", 30, "Column3"
      
   ElseIf (oItem.Key = "Hole_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Hole Summary", 1, "Layer1")
      oLayer.CComponents.Add "Hole Size", 30, "Column1"
      oLayer.CComponents.Add "Total Depth MDRT", 35, "Column2"
      oLayer.CComponents.Add "Total Depth TVDRT", 35, "Column3"
      
   ElseIf (oItem.Key = "Well_Completion_Details") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Well Completion", 1, "Layer1")
      oLayer.CComponents.Add "Plug #", 20, "Column1"
      oLayer.CComponents.Add "From", 20, "Column2"
      oLayer.CComponents.Add "To", 20, "Column3"
      oLayer.CComponents.Add "Comments", 40, "Column4"
      
   ElseIf (oItem.Key = "Formation_Tops") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Formation Tops", 9, "Layer1")
      oLayer.CComponents.Add "Formation Name", 28, "Column1"
      oLayer.CComponents.Add "MDRT", 10, "Column2"
      oLayer.CComponents.Add "TVDRT", 10, "Column3"
      oLayer.CComponents.Add "TVD" & g_ElevationCode, 10, "Column4"
      oLayer.CComponents.Add "Thickness", 12, "Column5"
      oLayer.CComponents.Add "Comments", 30, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Prepared By", 1, "Layer2")
      oLayer.CComponents.Add "Prepared By Caption", 50, "Column1"
      oLayer.CComponents.Add "Prepared By", 50, "Column2"
   
   ElseIf (oItem.Key = "Wireline_Logging_Temperature_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Log Suite", 1, "Layer1")
      oLayer.CComponents.Add "Suite No. Caption", 25, "Column1"
      oLayer.CComponents.Add "Suite No.", 25, "Column2"
      oLayer.CComponents.Add "Hole Size Caption", 25, "Column3"
      oLayer.CComponents.Add "Hole Size", 25, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Mud Data", 2, "Layer2")
      oLayer.CComponents.Add "Date Mud Check Caption", 17, "Column1"
      oLayer.CComponents.Add "Mud Check", 16, "Column2"
      oLayer.CComponents.Add "Circ Stopped Caption", 17, "Column3"
      oLayer.CComponents.Add "Circ. Stopped", 19, "Column4"
      oLayer.CComponents.Add "Circ. Time Caption", 15, "Column5"
      oLayer.CComponents.Add "Circ. Time", 16, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Log / Temperature", 5, "Layer3")
      oLayer.CComponents.Add "Run Number", 6, "Column1"
      oLayer.CComponents.Add "Tool String", 27, "Column2"
      oLayer.CComponents.Add "Logged Interval", 17, "Column3"
      oLayer.CComponents.Add "BHT / Time Since Last Circ.", 19, "Column4"
      oLayer.CComponents.Add "Comments", 31, "Column5"
   
   ElseIf (oItem.Key = "Wireline_Pressure_Summary") Then
   
   ElseIf (oItem.Key = "Sidewall_Core_Shot_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Suite", 1, "Layer1")
      oLayer.CComponents.Add "Suite # Caption", 25, "Column1"
      oLayer.CComponents.Add "Suite #", 25, "Column2"
      oLayer.CComponents.Add "Date Caption", 25, "Column3"
      oLayer.CComponents.Add "Date", 25, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run", 1, "Layer2")
      oLayer.CComponents.Add "Run # Caption", 25, "Column1"
      oLayer.CComponents.Add "Run #", 25, "Column2"
      oLayer.CComponents.Add "Tool String Caption", 25, "Column3"
      oLayer.CComponents.Add "Tool String", 25, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Shot Summary", 5, "Layer3")
      oLayer.CComponents.Add "SWC #", 10, "Column1"
      oLayer.CComponents.Add "Depth", 11, "Column2"
      oLayer.CComponents.Add "Shot Type", 14, "Column3"
      oLayer.CComponents.Add "Result", 15, "Column4"
      oLayer.CComponents.Add "Lithology", 25, "Column5"
      oLayer.CComponents.Add "Comments", 25, "Column6"
   
   ElseIf (oItem.Key = "Rotary_Coring_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Suite", 1, "Layer1")
      oLayer.CComponents.Add "Suite # Caption", 25, "Column1"
      oLayer.CComponents.Add "Suite #", 25, "Column2"
      oLayer.CComponents.Add "Date Caption", 25, "Column3"
      oLayer.CComponents.Add "Date", 25, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run", 1, "Layer2")
      oLayer.CComponents.Add "Run # Caption", 25, "Column1"
      oLayer.CComponents.Add "Run #", 25, "Column2"
      oLayer.CComponents.Add "Tool String Caption", 25, "Column3"
      oLayer.CComponents.Add "Tool String", 25, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Rotary Coring Summary", 5, "Layer3")
      oLayer.CComponents.Add "Core #", 10, "Column1"
      oLayer.CComponents.Add "Depth", 12, "Column2"
      oLayer.CComponents.Add "Lithology", 31, "Column3"
      oLayer.CComponents.Add "Recovery Length", 17, "Column4"
      oLayer.CComponents.Add "Comments", 30, "Column5"
   
   ElseIf (oItem.Key = "LWD_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("MWD / FEWD Interval Summary", 1, "Layer1")
      oLayer.CComponents.Add "Run", 7, "Column1"
      oLayer.CComponents.Add "Tool Description", 28, "Column2"
      oLayer.CComponents.Add "Start Interval", 10, "Column3"
      oLayer.CComponents.Add "End Interval", 10, "Column4"
      oLayer.CComponents.Add "Interval Logged", 10, "Column5"
      oLayer.CComponents.Add "Comments", 35, "Column6"
   
   ElseIf (oItem.Key = "Coring_Summary") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Coring Summary", 1, "Layer1")
      oLayer.CComponents.Add "Date", 14, "Column1"
      oLayer.CComponents.Add "Core #", 8, "Column2"
      oLayer.CComponents.Add "Cored Interval", 17, "Column3"
      oLayer.CComponents.Add "Cut", 9, "Column4"
      oLayer.CComponents.Add "Recovery", 11, "Column5"
      oLayer.CComponents.Add "Recovery %", 11, "Column6"
      oLayer.CComponents.Add "Comments", 30, "Column7"
   
   ElseIf (oItem.Key = "Cuttings_Descriptions") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Cuttings Descriptions", 1, "Layer1")
      oLayer.CComponents.Add "Interval", 15, "Column1"
      oLayer.CComponents.Add "Lithology %", 7, "Column2"
      oLayer.CComponents.Add "Lithology / Show Descriptions", 66, "Column3"
      oLayer.CComponents.Add "Ca (%)", 6, "Column4"
      oLayer.CComponents.Add "Mg (%)", 6, "Column5"
   
   ElseIf oItem.Key = "WL_WellData" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Well / Suite / Rig ", 1, "Layer1")
      oLayer.CComponents.Add "Well Name Caption", 14, "Column1"
      oLayer.CComponents.Add "Well Name", 22, "Column2"
      oLayer.CComponents.Add "Suite # Caption", 17, "Column3"
      oLayer.CComponents.Add "Suite #", 17, "Column4"
      oLayer.CComponents.Add "Rig Caption", 15, "Column5"
      oLayer.CComponents.Add "Rig", 19, "Column6"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Permit / 1st Log / Elevation", 1, "Layer2")
      oLayer.CComponents.Add "Permit Caption", 14, "Column1"
      oLayer.CComponents.Add "Permit", 22, "Column2"
      oLayer.CComponents.Add "Date 1st Log Caption", 17, "Column3"
      oLayer.CComponents.Add "Date 1st Log", 17, "Column4"
      oLayer.CComponents.Add "GL Elevation Caption", 15, "Column5"
      oLayer.CComponents.Add "GL Elevation", 19, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Latitude / Last Log/ Water Depth", 1, "Layer3")
      oLayer.CComponents.Add "Latitude Caption", 14, "Column1"
      oLayer.CComponents.Add "Latitude", 22, "Column2"
      oLayer.CComponents.Add "Date Last Log Caption", 17, "Column3"
      oLayer.CComponents.Add "Date Last Log", 17, "Column4"
      oLayer.CComponents.Add "Water Depth Caption", 15, "Column5"
      oLayer.CComponents.Add "Water Depth", 19, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Longitude / Depth Ref. / Witnesses", 1, "Layer4")
      oLayer.CComponents.Add "Longitude Caption", 14, "Column1"
      oLayer.CComponents.Add "Longitude", 22, "Column2"
      oLayer.CComponents.Add "Depth Ref. Caption", 17, "Column3"
      oLayer.CComponents.Add "Depth Ref.", 17, "Column4"
      oLayer.CComponents.Add "Witnesses Caption", 15, "Column5"
      oLayer.CComponents.Add "Witnesses", 19, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Easting / Depth Ref. Elev. / Engineers", 1, "Layer5")
      oLayer.CComponents.Add "Easting Caption", 14, "Column1"
      oLayer.CComponents.Add "Easting", 22, "Column2"
      oLayer.CComponents.Add "Depth Ref. Elev. Caption", 17, "Column3"
      oLayer.CComponents.Add "Depth Ref. Elev.", 17, "Column4"
      oLayer.CComponents.Add "Engineers Caption", 15, "Column5"
      oLayer.CComponents.Add "Engineers", 19, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Northing / Service Company", 1, "Layer6")
      oLayer.CComponents.Add "Northing Caption", 14, "Column1"
      oLayer.CComponents.Add "Northing", 22, "Column2"
      oLayer.CComponents.Add "Service Company Caption", 17, "Column3"
      oLayer.CComponents.Add "Service Company ", 17, "Column4"
      oLayer.CComponents.Add "Not used", 34, "Column5"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("UTM Zone", 1, "Layer7")
      oLayer.CComponents.Add "UTM Zone Caption", 14, "Column1"
      oLayer.CComponents.Add "UTM Zone", 22, "Column2"
      oLayer.CComponents.Add "Not used", 34, "Column3"
      oLayer.CComponents.Add "Not used", 34, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Geo. Datum", 1, "Layer8")
      oLayer.CComponents.Add "Geo. Datum Caption", 14, "Column1"
      oLayer.CComponents.Add "Geo. Datum", 22, "Column2"
      oLayer.CComponents.Add "Not used", 34, "Column3"
      oLayer.CComponents.Add "Not used", 34, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Ellipsoid", 1, "Layer9")
      oLayer.CComponents.Add "Ellipsoid Caption", 14, "Column1"
      oLayer.CComponents.Add "Ellipsoid", 22, "Column2"
      oLayer.CComponents.Add "Not used", 34, "Column3"
      oLayer.CComponents.Add "Not used", 34, "Column4"
      
   ElseIf oItem.Key = "WL_SuiteData" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Suite / Hole Size", 1, "Layer1")
      oLayer.CComponents.Add "Suite # Caption", 18, "Column1"
      oLayer.CComponents.Add "Suite #", 32, "Column2"
      oLayer.CComponents.Add "Hole Size Caption", 18, "Column3"
      oLayer.CComponents.Add "Hole Size", 32, "Column4"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Service Company / Total Depth", 1, "Layer2")
      oLayer.CComponents.Add "Service Company Caption", 18, "Column1"
      oLayer.CComponents.Add "Service Company", 32, "Column2"
      oLayer.CComponents.Add "Total Depth Caption", 18, "Column3"
      oLayer.CComponents.Add "Total Depth", 32, "Column4"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("1st Log / Witnesses", 1, "Layer3")
      oLayer.CComponents.Add "Date 1st Log Caption", 18, "Column1"
      oLayer.CComponents.Add "Date 1st Log", 32, "Column2"
      oLayer.CComponents.Add "Witnesses Caption", 18, "Column3"
      oLayer.CComponents.Add "Witnesses", 32, "Column4"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Last Log / Engineers", 1, "Layer4")
      oLayer.CComponents.Add "Date Last Log Caption", 18, "Column1"
      oLayer.CComponents.Add "Date Last Log", 32, "Column2"
      oLayer.CComponents.Add "Engineers Caption", 18, "Column3"
      oLayer.CComponents.Add "Engineers Depth", 32, "Column4"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Depth Ref.", 1, "Layer5")
      oLayer.CComponents.Add "Depth Ref. Caption", 18, "Column1"
      oLayer.CComponents.Add "Depth Ref.", 32, "Column2"
      oLayer.CComponents.Add "Not Used", 50, "Column3"
      
  
   ElseIf oItem.Key = "WL_HoleData" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Size/Seabed/Dev ", 1, "Layer1")
      oLayer.CComponents.Add "Hole Size Caption", 17, "Column1"
      oLayer.CComponents.Add "Hole Size", 19, "Column2"
      oLayer.CComponents.Add "Seabed Temp Caption", 17, "Column3"
      oLayer.CComponents.Add "Seabed Temp", 17, "Column4"
      oLayer.CComponents.Add "Max Hole Dev Caption", 16, "Column5"
      oLayer.CComponents.Add "Max Hole Dev", 18, "Column6"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Driller/Surface/Dev Depth", 1, "Layer2")
      oLayer.CComponents.Add "Driller's Depth Caption", 17, "Column1"
      oLayer.CComponents.Add "Driller's Depth", 19, "Column2"
      oLayer.CComponents.Add "Surface Temp Caption", 17, "Column3"
      oLayer.CComponents.Add "Surface Temp", 17, "Column4"
      oLayer.CComponents.Add "Max Dev Depth Caption", 16, "Column5"
      oLayer.CComponents.Add "Max Dev Depth", 18, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Logger/BHT", 1, "Layer3")
      oLayer.CComponents.Add "Logger's Depth Caption", 17, "Column1"
      oLayer.CComponents.Add "Logger's Depth", 19, "Column2"
      oLayer.CComponents.Add "Max BHT Caption", 17, "Column3"
      oLayer.CComponents.Add "Max BHT", 17, "Column4"
      oLayer.CComponents.Add "Not Used", 34, "Column5"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Survey", 1, "Layer4")
      oLayer.CComponents.Add "Survey Type Caption", 17, "Column1"
      oLayer.CComponents.Add "Survey Type", 19, "Column2"
      oLayer.CComponents.Add "Not Used", 34, "Column3"
      oLayer.CComponents.Add "Not Used", 34, "Column4"
      
   ElseIf oItem.Key = "WL_Operations" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Operations", 1, "Layer1")
      oLayer.CComponents.Add "Date", 13, "Column1"
      oLayer.CComponents.Add "Time From", 8, "Column2"
      oLayer.CComponents.Add "Time To", 8, "Column3"
      oLayer.CComponents.Add "Elapsed Time", 9, "Column4"
      oLayer.CComponents.Add "Cumm. Time", 9, "Column5"
      oLayer.CComponents.Add "Logging Code", 12, "Column6"
      oLayer.CComponents.Add "Event Description", 41, "Column7"
   
   ElseIf oItem.Key = "WL_Casing" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Casing Data", 1, "Layer1")
      oLayer.CComponents.Add "Casing String", 22, "Column1"
      oLayer.CComponents.Add "Shoe Depth MDRT", 13, "Column2"
      oLayer.CComponents.Add "Shoe Depth TVDRT", 13, "Column3"
      oLayer.CComponents.Add "Casing OD", 13, "Column4"
      oLayer.CComponents.Add "Casing ID", 13, "Column5"
      oLayer.CComponents.Add "Weight", 13, "Column6"
      oLayer.CComponents.Add "Hole Size", 13, "Column7"
   
   ElseIf oItem.Key = "WL_WaterBaseMud" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Water Base Mud Data", 1, "Layer1")
      oLayer.CComponents.Add "Date Mud Check", 9, "Column1"
      oLayer.CComponents.Add "Date Time Circ Stopped", 12, "Column2"
      oLayer.CComponents.Add "Circ Time", 5, "Column3"
      oLayer.CComponents.Add "Mud Type", 9, "Column4"
      oLayer.CComponents.Add "MW", 6, "Column5"
      oLayer.CComponents.Add "KCl", 6, "Column6"
      oLayer.CComponents.Add "Cl", 8, "Column7"
      oLayer.CComponents.Add "Barite", 8, "Column8"
      oLayer.CComponents.Add "Rmf", 12, "Column9"
      oLayer.CComponents.Add "Rm", 12, "Column10"
      oLayer.CComponents.Add "Rmc", 13, "Column11"
   
   ElseIf oItem.Key = "WL_OilBaseMud" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Oil Base Mud Data", 1, "Layer1")
      oLayer.CComponents.Add "Date Mud Check", 10, "Column1"
      oLayer.CComponents.Add "Sample From", 9, "Column2"
      oLayer.CComponents.Add "Date Time Circ Stopped", 15, "Column3"
      oLayer.CComponents.Add "Circ Time", 5, "Column4"
      oLayer.CComponents.Add "Mud Type", 14, "Column5"
      oLayer.CComponents.Add "MW", 6, "Column6"
      oLayer.CComponents.Add "Water Phase CaCl2", 7, "Column7"
      oLayer.CComponents.Add "Water Phase Salinity", 7, "Column8"
      oLayer.CComponents.Add "Fluid Loss", 8, "Column9"
      oLayer.CComponents.Add "Electrical Stability", 9, "Column10"
      oLayer.CComponents.Add "Ester Water Ratio", 10, "Column11"
   
   ElseIf oItem.Key = "WL_Temp" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Mud Data", 1, "Layer1")
      oLayer.CComponents.Add "Date Mud Check Caption", 17, "Column1"
      oLayer.CComponents.Add "Mud Check", 16, "Column2"
      oLayer.CComponents.Add "Circ Stopped Caption", 17, "Column3"
      oLayer.CComponents.Add "Circ. Stopped", 19, "Column4"
      oLayer.CComponents.Add "Circ. Time Caption", 15, "Column5"
      oLayer.CComponents.Add "Circ. Time", 16, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Temperature", 5, "Layer2")
      oLayer.CComponents.Add "Run Number", 6, "Column1"
      oLayer.CComponents.Add "Run Date", 12, "Column2"
      oLayer.CComponents.Add "Tool String", 29, "Column3"
      oLayer.CComponents.Add "Max BHT", 10, "Column4"
      oLayer.CComponents.Add "Max BHT Depth", 10, "Column5"
      oLayer.CComponents.Add "Date Time Logger on Bottom", 20, "Column6"
      oLayer.CComponents.Add "Time Since Circ. Stopped", 13, "Column7"
   
   ElseIf oItem.Key = "WL_RunSummary" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run Summary", 1, "Layer1")
      oLayer.CComponents.Add "Run Number", 6, "Column1"
      oLayer.CComponents.Add "Tool String", 25, "Column2"
      oLayer.CComponents.Add "Log From Depth", 8, "Column3"
      oLayer.CComponents.Add "Log To Depth", 8, "Column4"
      oLayer.CComponents.Add "Log From Depth", 8, "Column5"
      oLayer.CComponents.Add "Log To Depth", 8, "Column6"
      oLayer.CComponents.Add "Comments", 37, "Column7"
      
   
   'Sidewall Coring
   ElseIf oItem.Key = "SWC_ShotHeader" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Well / Service Company", 1, "Layer1")
      oLayer.CComponents.Add "Well Name Caption", 15, "Column1"
      oLayer.CComponents.Add "Well Name", 25, "Column2"
      oLayer.CComponents.Add "Service Company Caption", 25, "Column3"
      oLayer.CComponents.Add "Service Company", 35, "Column4"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Suite # / Engineers", 1, "Layer2")
      oLayer.CComponents.Add "Suite # Caption", 15, "Column1"
      oLayer.CComponents.Add "Suite #", 25, "Column2"
      oLayer.CComponents.Add "Logging Engineers Caption", 25, "Column3"
      oLayer.CComponents.Add "Logging Engineers", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run # / Witnesses", 1, "Layer3")
      oLayer.CComponents.Add "Run # Caption", 15, "Column1"
      oLayer.CComponents.Add "Run #", 25, "Column2"
      oLayer.CComponents.Add "Witnesses Caption", 25, "Column3"
      oLayer.CComponents.Add "Witnesses", 35, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run Date / Hole Size", 1, "Layer4")
      oLayer.CComponents.Add "Run Date Caption", 15, "Column1"
      oLayer.CComponents.Add "Run Date", 25, "Column2"
      oLayer.CComponents.Add "Hole Size Caption", 25, "Column3"
      oLayer.CComponents.Add "Hole Size", 35, "Column4"
      
   ElseIf oItem.Key = "SWC_ShotTotals" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Attempted / Bought / Misfires", 1, "Layer1")
      oLayer.CComponents.Add "Total Cores Attempted Caption", 23, "Column1"
      oLayer.CComponents.Add "Total Cores Attempted", 10, "Column2"
      oLayer.CComponents.Add "Total Cores Bought Caption", 23, "Column3"
      oLayer.CComponents.Add "Total Cores Bought", 10, "Column4"
      oLayer.CComponents.Add "Total Misfires Caption", 23, "Column5"
      oLayer.CComponents.Add "Total Misfires", 11, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Lost / Empty / Rejected", 1, "Layer2")
      oLayer.CComponents.Add "Total Cores Lost in Hole Caption", 23, "Column1"
      oLayer.CComponents.Add "Total Cores Lost in Hole", 10, "Column2"
      oLayer.CComponents.Add "Total Cores Empty Caption", 23, "Column3"
      oLayer.CComponents.Add "Total Cores Empty", 10, "Column4"
      oLayer.CComponents.Add "Total Rejected Caption", 23, "Column5"
      oLayer.CComponents.Add "Total Rejected", 11, "Column6"
      
   ElseIf oItem.Key = "SWC_Shots" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Shots", 1, "Layer1")
      With oLayer.CComponents
         .Add "Shot #", 4, "Column1"
         .Add "SWC #", 4, "Column2"
         .Add "SWC Depth", 5, "Column3"
         .Add "Bullet Type", 8, "Column4"
         .Add "Ring Size", 8, "Column5"
         .Add "Charge", 5, "Column6"
         .Add "GR", 4, "Column7"
         .Add "Sonic Delta t", 4, "Column8"
         .Add "Hole Size", 4, "Column9"
         .Add "Expected Lithology", 8, "Column10"
         .Add "Shot Type", 8, "Column11"
         .Add "Ten. Pull", 4, "Column12"
         .Add "Result", 8, "Column13"
         .Add "Rec. Length", 4, "Column14"
         .Add "Recovery Quality", 8, "Column15"
         .Add "Comments", 14, "Column16"
      End With
      
   ElseIf oItem.Key = "SWC_Remarks" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Remarks", 1, "Layer1")
      oLayer.CComponents.Add "Remarks", 100, "Column1"
   
   ElseIf (oItem.Key = "SWC_Descriptions") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Descriptions", 1, "Layer1")
      oLayer.CComponents.Add "Shot No.", 6, "Column1"
      oLayer.CComponents.Add "SWC No", 6, "Column2"
      oLayer.CComponents.Add "SWC Depth", 9, "Column3"
      oLayer.CComponents.Add "Rec. Length", 8, "Column4"
      oLayer.CComponents.Add "Shot Type", 13, "Column5"
      oLayer.CComponents.Add "Lithology / Shows", 58, "Column6"
   
   'Wireline Pressures
   ElseIf (oItem.Key = "WLP_RunData") Then
      stdFuncs.CReportObjects.Add oItem.Text, 50, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run No", 1, "Layer1")
      oLayer.CComponents.Add "Run No Caption", 50, "Column1"
      oLayer.CComponents.Add "Run No", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Tool String", 1, "Layer2")
      oLayer.CComponents.Add "Tool String Caption", 50, "Column1"
      oLayer.CComponents.Add "Tool String", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Run Date", 1, "Layer3")
      oLayer.CComponents.Add "Run Date Caption", 50, "Column1"
      oLayer.CComponents.Add "Run Date", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Logger On Botton", 1, "Layer4")
      oLayer.CComponents.Add "Date Time Logger On Bottom Caption", 50, "Column1"
      oLayer.CComponents.Add "Date Time Logger On Bottom", 50, "Column2"
      
   
   ElseIf (oItem.Key = "WLP_ToolData") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Tool Type/Gauge Type", 1, "Layer1")
      With oLayer.CComponents
         .Add "Tool Type Caption", 18, "Column1"
         .Add "Tool Type", 22, "Column2"
         .Add "Quartz Gauge Type Caption", 23, "Column3"
         .Add "Quartz Gauge Type", 37, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Probe Type/Tool Config", 1, "Layer2")
      With oLayer.CComponents
         .Add "Probe Type Caption", 18, "Column1"
         .Add "Probe Type", 22, "Column2"
         .Add "Tool Configuration Caption", 23, "Column3"
         .Add "Tool Configuration", 37, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Probe Diameter", 1, "Layer3")
      With oLayer.CComponents
         .Add "Probe Diameter Caption", 18, "Column1"
         .Add "Probe Diameter", 22, "Column2"
         .Add "Not Used", 60, "Column3"
      End With
      
   ElseIf (oItem.Key = "WLP_PressureData") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Pressure Data", 1, "Layer1")
      With oLayer.CComponents
         .Add "Pretest Number", 6, "Column1"
         .Add "Mini Pretest Number", 6, "Column2"
         .Add "Pretest Depth MD", 6, "Column3"
         .Add "Pretest Depth TVD" & g_ElevationCode, 6, "Column4"
         .Add "Hydro. Before", 6, "Column5"
         .Add "Draw Down Vol", 6, "Column6"
         .Add "Initial Pressure", 6, "Column7"
         .Add "Final Pressure", 6, "Column8"
         .Add "Gauge Temp.", 6, "Column9"
         .Add "Hydro After.", 6, "Column10"
         .Add "Mobility", 6, "Column11"
         .Add "Sample Taken", 6, "Column12"
         .Add "Comments", 28, "Column13"
      End With
   'Wireline Pressure Sampling
   ElseIf (oItem.Key = "WLSPL_Header") Then    'Sampling Header
      'dtDateTime = Now
      'sKey = "WLSPL_Header"
      sKey = oItem.Key
      'sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
      'sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
      'Set oNode = tvwReport.Nodes.Add(oNode, tvwNext, sKey, "Sample Header")
      stdFuncs.CTexts.Add "Sample Header", "{SAMPLE}", sKey
   
   ElseIf (oItem.Key = "WLSPL_PreTest") Then    'PreTest Data
      stdFuncs.CReportObjects.Add oItem.Text, 33.33, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Pretest No", 1, "Layer1")
      oLayer.CComponents.Add "Pretest No Caption", 50, "Column1"
      oLayer.CComponents.Add "Pretest No", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Depth MD", 1, "Layer2")
      oLayer.CComponents.Add "Depth MD Caption", 50, "Column1"
      oLayer.CComponents.Add "Depth MD", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Depth TVD" & g_ElevationCode, 1, "Layer3")
      oLayer.CComponents.Add "Depth TVD" & g_ElevationCode & " Caption", 50, "Column1"
      oLayer.CComponents.Add "Depth TVD" & g_ElevationCode, 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("FSIP", 1, "Layer4")
      oLayer.CComponents.Add "FSIP Caption", 50, "Column1"
      oLayer.CComponents.Add "FSIP", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Gauge Temp", 1, "Layer5")
      oLayer.CComponents.Add "Gauge Temp Caption", 50, "Column1"
      oLayer.CComponents.Add "Gauge Temp", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Mobility", 1, "Layer6")
      oLayer.CComponents.Add "Mobility Caption", 50, "Column1"
      oLayer.CComponents.Add "Mobility", 50, "Column2"
   
   ElseIf (oItem.Key = "WLSPL_Sampling") Then   'Sampling Data
      stdFuncs.CReportObjects.Add oItem.Text, 33.33, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Vol. Pumped", 1, "Layer1")
      oLayer.CComponents.Add "Vol. Pumped Caption", 50, "Column1"
      oLayer.CComponents.Add "Vol. Pumped", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("OFA Color", 1, "Layer2")
      oLayer.CComponents.Add "OFA Color Caption", 50, "Column1"
      oLayer.CComponents.Add "OFA Color", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("OFA Fluid Type", 1, "Layer3")
      oLayer.CComponents.Add "OFA Fluid Type Caption", 50, "Column1"
      oLayer.CComponents.Add "OFA Fluid Type", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Resitivity Initial", 1, "Layer4")
      oLayer.CComponents.Add "Resitivity Initial Caption", 50, "Column1"
      oLayer.CComponents.Add "Resitivity Initial", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Resitivity Final", 1, "Layer5")
      oLayer.CComponents.Add "Resitivity Final Caption", 50, "Column1"
      oLayer.CComponents.Add "Resitivity Final", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Pump Time", 1, "Layer6")
      oLayer.CComponents.Add "Pump Time Caption", 50, "Column1"
      oLayer.CComponents.Add "Pump Time", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sampling Time", 1, "Layer7")
      oLayer.CComponents.Add "Sampling Time Caption", 50, "Column1"
      oLayer.CComponents.Add "Sampling Time", 50, "Column2"
   
   ElseIf (oItem.Key = "WLSPL_Chamber") Then   'Chamber Data
      stdFuncs.CReportObjects.Add oItem.Text, 33.33, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample Date", 1, "Layer1")
      oLayer.CComponents.Add "Sample Date Caption", 50, "Column1"
      oLayer.CComponents.Add "Sample Date", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Chamber Size", 1, "Layer2")
      oLayer.CComponents.Add "Chamber Size Caption", 50, "Column1"
      oLayer.CComponents.Add "Chamber Size", 50, "Column2"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Chamber No", 1, "Layer3")
      oLayer.CComponents.Add "Chamber No Caption", 50, "Column1"
      oLayer.CComponents.Add "Chamber No", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Chamber Press", 1, "Layer4")
      oLayer.CComponents.Add "Chamber Press Caption", 50, "Column1"
      oLayer.CComponents.Add "Chamber Press", 50, "Column2"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments Caption", 1, "Layer5")
      oLayer.CComponents.Add "Comments Caption", 100, "Column1"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments", 1, "Layer6")
      oLayer.CComponents.Add "Comments", 100, "Column1"

   ElseIf (oItem.Key = "WLSPL_GasSample") Then   'HydroCarbon Gas Sample
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample # / C1 / iC5", 1, "Layer1")
      With oLayer.CComponents
         .Add "Sample No Caption", 16, "Column1"
         .Add "Sample No", 22, "Column2"
         .Add "C1 Caption", 10, "Column3"
         .Add "C1", 21, "Column4"
         .Add "iC5 Caption", 10, "Column5"
         .Add "iC5", 21, "Column6"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample Type / C2 / nC5", 1, "Layer2")
      With oLayer.CComponents
         .Add "Sample Type Caption", 16, "Column1"
         .Add "Sample Type", 22, "Column2"
         .Add "C2 Caption", 10, "Column3"
         .Add "C2", 21, "Column4"
         .Add "nC5 Caption", 10, "Column5"
         .Add "nC5", 21, "Column6"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Volume / C3 / C6+", 1, "Layer3")
      With oLayer.CComponents
         .Add "Volume Caption", 16, "Column1"
         .Add "Volume", 22, "Column2"
         .Add "C3 Caption", 10, "Column3"
         .Add "C3", 21, "Column4"
         .Add "C6+ Caption", 10, "Column5"
         .Add "C6+", 21, "Column6"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Density / iC4 / CO2", 1, "Layer4")
      With oLayer.CComponents
         .Add "Density Caption", 16, "Column1"
         .Add "Density", 22, "Column2"
         .Add "iC4 Caption", 10, "Column3"
         .Add "iC4", 21, "Column4"
         .Add "CO2 Caption", 10, "Column5"
         .Add "CO2", 21, "Column6"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("nC4 / H2S", 1, "Layer5")
      With oLayer.CComponents
         .Add "Not Used", 16, "Column1"
         .Add "Not Used", 22, "Column2"
         .Add "nC4 Caption", 10, "Column3"
         .Add "nC4", 21, "Column4"
         .Add "H2S Caption", 10, "Column5"
         .Add "H2S", 21, "Column6"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments", 1, "Layer6")
      oLayer.CComponents.Add "Comments Caption", 16, "Column1"
      oLayer.CComponents.Add "Comments", 84, "Column2"

'
   ElseIf (oItem.Key = "WLSPL_HCSample") Then   'HydroCarbon Fluid Samples
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample # / Pour Point", 1, "Layer1")
      oLayer.CComponents.Add "Sample No Caption", 20, "Column1"
      oLayer.CComponents.Add "Sample No", 30, "Column2"
      oLayer.CComponents.Add "Pour Point Caption", 20, "Column3"
      oLayer.CComponents.Add "Pour Point", 30, "Column4"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample Type / API Gravity", 1, "Layer2")
      oLayer.CComponents.Add "Sample Type Caption", 20, "Column1"
      oLayer.CComponents.Add "Sample Type", 30, "Column2"
      oLayer.CComponents.Add "API Gravity Caption", 20, "Column3"
      oLayer.CComponents.Add "API Gravity", 30, "Column4"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Volume / Gas Oil Ratio", 1, "Layer3")
      oLayer.CComponents.Add "Volume Caption", 20, "Column1"
      oLayer.CComponents.Add "Volume", 30, "Column2"
      oLayer.CComponents.Add "Gas Oil Ratio Caption", 20, "Column3"
      oLayer.CComponents.Add "Gas Oil Ratio", 30, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Color", 1, "Layer4")
      oLayer.CComponents.Add "Color Caption", 20, "Column1"
      oLayer.CComponents.Add "Color", 80, "Column2"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Fluor", 1, "Layer5")
      oLayer.CComponents.Add "Fluor Caption", 20, "Column1"
      oLayer.CComponents.Add "Fluor", 80, "Column2"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments", 1, "Layer6")
      oLayer.CComponents.Add "Comments Caption", 20, "Column1"
      oLayer.CComponents.Add "Comments", 80, "Column2"

   ElseIf (oItem.Key = "WLSPL_FluidSample") Then   'Fluid Samples
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample # / Chlorides / Tracer", 1, "Layer1")
      oLayer.CComponents.Add "Sample No Caption", 16, "Column1"
      oLayer.CComponents.Add "Sample No", 21, "Column2"
      oLayer.CComponents.Add "Chlorides Caption", 11, "Column3"
      oLayer.CComponents.Add "Chlorides", 20, "Column4"
      oLayer.CComponents.Add "Tracer Caption", 11, "Column5"
      oLayer.CComponents.Add "Tracer", 21, "Column6"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Sample Type / K+ / Rw", 1, "Layer2")
      oLayer.CComponents.Add "Sample Type Caption", 16, "Column1"
      oLayer.CComponents.Add "Sample Type", 21, "Column2"
      oLayer.CComponents.Add "K+ Caption", 11, "Column3"
      oLayer.CComponents.Add "K+", 20, "Column4"
      oLayer.CComponents.Add "Rw Caption", 11, "Column5"
      oLayer.CComponents.Add "Rw", 21, "Column6"
   
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Volume / pH / Rw Temp", 1, "Layer3")
      oLayer.CComponents.Add "Volume Caption", 16, "Column1"
      oLayer.CComponents.Add "Volume", 21, "Column2"
      oLayer.CComponents.Add "pH Caption", 11, "Column3"
      oLayer.CComponents.Add "pH", 20, "Column4"
      oLayer.CComponents.Add "Rw Temp Caption", 11, "Column5"
      oLayer.CComponents.Add "Rw Temp", 21, "Column6"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Density / NO3", 1, "Layer4")
      oLayer.CComponents.Add "Density Caption", 16, "Column1"
      oLayer.CComponents.Add "Density", 21, "Column2"
      oLayer.CComponents.Add "NO3 Caption", 11, "Column3"
      oLayer.CComponents.Add "NO3", 20, "Column4"
      oLayer.CComponents.Add "Not Used", 32, "Column5"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Color", 1, "Layer5")
      oLayer.CComponents.Add "Color Caption", 16, "Column1"
      oLayer.CComponents.Add "Color", 84, "Column2"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Fluor", 1, "Layer6")
      oLayer.CComponents.Add "Fluor Caption", 16, "Column1"
      oLayer.CComponents.Add "Fluor", 84, "Column2"

      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments", 1, "Layer7")
      oLayer.CComponents.Add "Comments Caption", 16, "Column1"
      oLayer.CComponents.Add "Comments", 84, "Column2"
''
   'Rotary Sidewall Coring
   ElseIf oItem.Key = "RSWC_Data" Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Data", 1, "Layer1")
      With oLayer.CComponents
         .Add "Core #", 7, "Column1"
         .Add "Core Depth", 8, "Column2"
         .Add "Coring Time", 8, "Column3"
         .Add "Bit Travel", 8, "Column4"
         .Add "Cut %", 6, "Column5"
         .Add "Cut Length", 8, "Column6"
         .Add "Rec. Length", 8, "Column7"
         .Add "Rec. Quality", 10, "Column8"
         .Add "Sep. Disk Used?", 7, "Column9"
         .Add "Sep. Disk Type", 10, "Column10"
         .Add "Comments", 20, "Column11"
      End With
      
   ElseIf (oItem.Key = "RSWC_Descriptions") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Descriptions", 1, "Layer1")
      oLayer.CComponents.Add "Core #", 10, "Column1"
      oLayer.CComponents.Add "Core Depth", 10, "Column2"
      oLayer.CComponents.Add "Lithology / Shows", 80, "Column3"
''
   'Coring
   ElseIf (oItem.Key = "CORE_Header") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Core # / Date", 1, "Layer1")

      lWidCol1 = 20
      lWidCol2 = 25
      lWidCol3 = 20
      lWidCol4 = 100 - (lWidCol1 + lWidCol2 + lWidCol3) '35
      
      oLayer.CComponents.Add "Core Number Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Core Number", lWidCol2, "Column2"
      oLayer.CComponents.Add "Date Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Date", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Hole Size / Service Co.", 1, "Layer2")
      oLayer.CComponents.Add "Hole Size Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Hole Size", lWidCol2, "Column2"
      oLayer.CComponents.Add "Service Company Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Service Company", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Barrel Length / Core Diameter", 1, "Layer3")
      oLayer.CComponents.Add "Barrel Length Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Barrel Length", lWidCol2, "Column2"
      oLayer.CComponents.Add "Core Diameter Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Core Diameter", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Barrel Type / Bit Type", 1, "Layer4")
      oLayer.CComponents.Add "Barrel Type Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Barrel Type", lWidCol2, "Column2"
      oLayer.CComponents.Add "Bit Type Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Bit Type", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Mud Type / Start Depth", 1, "Layer5")
      oLayer.CComponents.Add "Mud Type Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Mud Type", lWidCol2, "Column2"
      oLayer.CComponents.Add "Start Depth Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Start Depth", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Mud Weight / End Depth", 1, "Layer6")
      oLayer.CComponents.Add "Mud Weight Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Mud Weight", lWidCol2, "Column2"
      oLayer.CComponents.Add "End Depth Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "End Depth", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("ROP Min / Cut Length", 1, "Layer7")
      oLayer.CComponents.Add "ROP Min Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "ROP Min", lWidCol2, "Column2"
      oLayer.CComponents.Add "Cut Length Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Cut Length", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("ROP Max / Rec. Length", 1, "Layer8")
      oLayer.CComponents.Add "ROP Max Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "ROP Max", lWidCol2, "Column2"
      oLayer.CComponents.Add "Recovery Length Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Recovery Length", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("ROP Avg / Formation", 1, "Layer9")
      oLayer.CComponents.Add "ROP Avg Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "ROP Avg", lWidCol2, "Column2"
      oLayer.CComponents.Add "Formation Caption", lWidCol3, "Column3"
      oLayer.CComponents.Add "Formation", lWidCol4, "Column4"
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Comments", 1, "Layer10")
      oLayer.CComponents.Add "Comments Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Comments", 100 - lWidCol1, "Column2"
   
   ElseIf (oItem.Key = "CORE_Descriptions") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Descriptions", 1, "Layer1")
      oLayer.CComponents.Add "Core Chip #", 10, "Column1"
      oLayer.CComponents.Add "Chip Depth", 10, "Column2"
      oLayer.CComponents.Add "Lithology / Shows", 80, "Column3"
   
   
   ElseIf (oItem.Key = "UNIT_Category") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Unit Category", 1, "Layer1")
      lWidCol1 = 35
      lWidCol2 = 5
      lWidCol3 = 20
      lWidCol4 = 100 - (lWidCol1 + lWidCol2 + lWidCol3)
      
      With oLayer.CComponents
         .Add "Category", lWidCol1, "Column01"
         .Add "SI Flag", lWidCol2, "Column02"
         .Add "Unit Name", lWidCol3, "Column03"
         .Add "Unit Long Name", lWidCol4, "Column04"
      End With
   
   ElseIf (oItem.Key = "UNIT_Selected") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Unit Selected", 1, "Layer1")
      lWidCol1 = 30
      lWidCol2 = 20
      lWidCol3 = 10
      lWidCol4 = 10
      lWidCol5 = 10
      lWidCol6 = 10
      lWidCol7 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6)
      
      With oLayer.CComponents
         .Add "Field Name", lWidCol1, "Column01"
         .Add "Category", lWidCol2, "Column02"
         .Add "Internal Units (SI)", lWidCol3, "Column03"
         .Add "Metric Units", lWidCol4, "Column04"
         .Add "Imperial Units", lWidCol5, "Column05"
         .Add "API Units", lWidCol6, "Column06"
         .Add "Custom Units", lWidCol7, "Column07"
      End With
   
   ElseIf (oItem.Key = "TOP_Header") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Well / Date", 1, "Layer1")
      lWidCol1 = 20
      lWidCol2 = 35
      lWidCol3 = 18
      lWidCol4 = 27
      With oLayer.CComponents
         .Add "Well Name Caption", lWidCol1, "Column1"
         .Add "Well Name", lWidCol2, "Column2"
         .Add "Date Caption", lWidCol3, "Column3"
         .Add "Date", lWidCol4, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Licence / Field", 1, "Layer2")
      With oLayer.CComponents
         .Add "License/Permit Caption", lWidCol1, "Column1"
         .Add "License/Permit", lWidCol2, "Column2"
         .Add "Field Caption", lWidCol3, "Column3"
         .Add "Field", lWidCol4, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Perm. Datum / RT-Datum", 1, "Layer3")
      With oLayer.CComponents
         .Add "Permanent Datum Caption", lWidCol1, "Column1"
         .Add "Permanent Datum", lWidCol2, "Column2"
         .Add "Rig RT - Datum Caption", lWidCol3, "Column3"
         .Add "Rig RT - Datum", lWidCol4, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Water Depth / GL Elevation", 1, "Layer4")
      With oLayer.CComponents
         .Add "Water Depth Caption", lWidCol1, "Column1"
         .Add "Water Depth", lWidCol2, "Column2"
         .Add "GL Elevation Caption", lWidCol3, "Column3"
         .Add "GL Elevation", lWidCol4, "Column4"
      End With
      
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Primary Objective", 1, "Layer5")
      oLayer.CComponents.Add "Primary Objective(s) Caption", lWidCol1, "Column1"
      oLayer.CComponents.Add "Primary Objective", 100 - lWidCol1, "Column2"
   
   ElseIf (oItem.Key = "TOP_Formations") Then
      stdFuncs.CReportObjects.Add oItem.Text, 100, True, oItem.Key
      Set oLayer = stdFuncs.CReportObjects(oItem.Key).CLayers.Add("Top_Formations", 9, "Layer1")
      oLayer.CComponents.Add "Formation Name", 20, "Column1"
      oLayer.CComponents.Add "MDRT", 8, "Column2"
      oLayer.CComponents.Add "TVDRT", 9, "Column3"
      oLayer.CComponents.Add "TVD" & g_ElevationCode, 10, "Column4"
      oLayer.CComponents.Add "MDRT", 8, "Column5"
      oLayer.CComponents.Add "TVDRT", 9, "Column6"
      oLayer.CComponents.Add "TVD" & g_ElevationCode, 10, "Column7"
      oLayer.CComponents.Add "Diff. TVT", 7, "Column8"
      oLayer.CComponents.Add "Picks Based On", 19, "Column9"
   
   Else
      
      If Left$(oItem.Key, 5) = "WELL_" Then
         Objects_WELL oItem.Key, oItem.Text        'WELL Objects
      ElseIf Left$(oItem.Key, 4) = "DGR_" Then
         Objects_DGR oItem.Key, oItem.Text         'Morning Report (DGR) Objects
      
      ElseIf Left$(oItem.Key, 4) = "LWD_" Then
         Objects_LWD oItem.Key, oItem.Text         'LWD Objects
   
      ElseIf Left$(oItem.Key, 5) = "LESN_" Then
         Objects_LESN oItem.Key, oItem.Text        'Lessons Objects
      
      ElseIf Left$(oItem.Key, 5) = "DISC_" Then
         Objects_DISC oItem.Key, oItem.Text        'Discussion Objects
      End If
   End If
   
   
   bChangesMade = True
  
   oItem.ForeColor = vbGrayText
  
 'End If
 
   'If oParent.Children Then
   If oItem.Children > 0 Then
      If oParent Is Nothing Then
         Set oParent = oNode 'Report Node just added
         Set oItem = oItem.Child
      Else
         If Not (oItem.Next Is Nothing) Then
            Set oItem = oItem.Next
         Else
            Set oItem = Nothing
         End If
      End If
      
'      If oItem.Children And (oItem = oParent) Then
'         Set oParent = oNode 'Report Node just added
'         Set oItem = oItem.Child
'      Else
'         If Not (oItem.Next Is Nothing) Then
'            Set oItem = oItem.Next
'         Else
'            Set oItem = Nothing
'         End If
'      End If
      'If oItem.Next Then
      'Set oItem = oItem.Next
      'End If
   Else
      If Not (oParent Is Nothing) Then
         If Not (oItem.Next Is Nothing) Then
            Set oItem = oItem.Next
         Else
            Set oItem = Nothing
         End If
      Else
         Set oItem = Nothing
      End If
   End If
   
TryNextOne:
  
Loop
'Next

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub tvwSections_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
   bOkToDrag = False
   tvwReport.Drag vbEndDrag
   If bDragging Then
      bDragging = False
   End If

End Sub


Private Sub SetupReportParams(sSection As String, cCollection As Collection)
Dim oNode As MSComctlLib.Node
   
   'Set cCollection = New Collection
   
   On Error Resume Next
   Set oNode = tvwParams.Nodes(sSection)
   On Error GoTo err_handler

   If Not (oNode Is Nothing) Then
      If oNode.Children Then
         Set oNode = oNode.Child
         Do While Not (oNode Is Nothing)
            If oNode.Checked Then
               cCollection.Add oNode.Key
            End If
            Set oNode = oNode.Next
         Loop
      End If
   End If

exit_sub:
   ReleaseObject oNode
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub Objects_DGR(ByVal sItemKey As String, ByVal sItemText As String)
Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim oLayer As PDSIReport.CLayer

   Select Case sItemKey
      Case "DGR_Header":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 20: lWidCol2 = 26: lWidCol3 = 21: lWidCol4 = 100 - (lWidCol1 + lWidCol2 + lWidCol3)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Date / Rig", 1, "Layer01")
         oLayer.CComponents.Add "Date Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Date", lWidCol2, "Column2"
         oLayer.CComponents.Add "Rig Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Rig", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Report / Bit Diam.", 1, "Layer02")
         oLayer.CComponents.Add "Report Number Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Report Number", lWidCol2, "Column2"
         oLayer.CComponents.Add "Bit Diameter Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Bit Diameter", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Period / Casing", 1, "Layer03")
         oLayer.CComponents.Add "Report Period Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Report Period", lWidCol2, "Column2"
         oLayer.CComponents.Add "Last Casing Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Last Casing", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Spud / FIT", 1, "Layer04")
         oLayer.CComponents.Add "Spud Date Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Spud Date", lWidCol2, "Column2"
         oLayer.CComponents.Add "FIT Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "FIT", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Days From Spud / Mud Weight", 1, "Layer05")
         oLayer.CComponents.Add "Days From Spud Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Days From Spud", lWidCol2, "Column2"
         oLayer.CComponents.Add "Mud Weight Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Mud Weight", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("24hr Depth / Mud Type", 1, "Layer06")
         oLayer.CComponents.Add "Depth @ 2400 Hrs Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Depth @ 2400 Hrs", lWidCol2, "Column2"
         oLayer.CComponents.Add "Mud Type Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Mud Type", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Mud Type", 1, "Layer07")
         oLayer.CComponents.Add "Not Used", lWidCol1, "Column1"
         oLayer.CComponents.Add "Not Used", lWidCol2, "Column2"
         oLayer.CComponents.Add "Mud Type Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Mud Type", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lag Depth / Mud Chlorides", 1, "Layer08")
         oLayer.CComponents.Add "Lag Depth Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Lag Depth", lWidCol2, "Column2"
         oLayer.CComponents.Add "Mud Chlorides Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Mud Chlorides", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Last Depth / Pore Pressure", 1, "Layer09")
         oLayer.CComponents.Add "Last Depth Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Last Depth", lWidCol2, "Column2"
         oLayer.CComponents.Add "Est. Pore Pressure Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Est. Pore Pressure", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Progress / DXC", 1, "Layer10")
         oLayer.CComponents.Add "Progress Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Progress", lWidCol2, "Column2"
         oLayer.CComponents.Add "DXC Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "DXC", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Water Depth / Last Survey", 1, "Layer11")
         oLayer.CComponents.Add "Water Depth Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Water Depth", lWidCol2, "Column2"
         oLayer.CComponents.Add "Last Survey Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Last Survey", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("RT / Deviation", 1, "Layer12")
         oLayer.CComponents.Add "RT Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "RT", lWidCol2, "Column2"
         oLayer.CComponents.Add "Deviation Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Deviation", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("AFE Code", 1, "Cost to Date")
         oLayer.CComponents.Add "AFE Code Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "AFE Code", lWidCol2, "Column2"
         oLayer.CComponents.Add "Cost to Date Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Cost to Date", lWidCol4, "Column4"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("AFE Amount", 1, "Layer14")
         oLayer.CComponents.Add "AFE Amount Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "AFE Amount", lWidCol2, "Column2"
         oLayer.CComponents.Add "Not used", lWidCol3 + lWidCol4, "Column3"
      
      Case "DGR_Operations":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGROperations", 1, "Layer1")
         oLayer.CComponents.Add "24 Hour Summary", 100, "Column1"
      
      Case "DGR_H24Plan":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGRPlannedOps", 1, "Layer1")
         oLayer.CComponents.Add "Planned 24 Hour Operations", 100, "Column1"
      
      Case "DGR_CurrentOps":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGRCurrentOps", 1, "Layer1")
         oLayer.CComponents.Add "Current Operation", 100, "Column1"
      
      Case "DGR_Lithology":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 20
         lWidCol2 = 100 - (lWidCol1)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Interval", 1, "Layer1")
         oLayer.CComponents.Add "Interval Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Interval", lWidCol2, "Column2"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("ROP Range", 1, "Layer2")
         oLayer.CComponents.Add "ROP (Range) Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "ROP (Range)", lWidCol2, "Column2"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("ROP Average", 1, "Layer3")
         oLayer.CComponents.Add "ROP Average Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "ROP Average", lWidCol2, "Column2"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lithology", 4, "Layer4")
         oLayer.CComponents.Add "Lithology", 100, "Column1"
      
      Case "DGR_Fluorescence":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Fluorescence", 1, "Layer1")
         oLayer.CComponents.Add "Hydrocarbon Fluorescence", 100, "Column1"
      
      Case "DGR_Formation":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Formation", 1, "Layer1")
         oLayer.CComponents.Add "Formation Pressure Estimation", 100, "Column1"
      
      Case "DGR_Sample":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Sample", 1, "Layer1")
         oLayer.CComponents.Add "Sample Quality", 100, "Column1"
      
      Case "DGR_MudLog":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_MudLog", 1, "Layer1")
         oLayer.CComponents.Add "Mud Logging Equipment / Personnel", 100, "Column1"
      
      Case "DGR_MWD":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_MWD", 1, "Layer1")
         oLayer.CComponents.Add "MWD", 100, "Column1"
      
      Case "DGR_Wireline":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Wireline", 1, "Layer1")
         oLayer.CComponents.Add "Wireline", 100, "Column1"
      
      Case "DGR_Remarks":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Remarks", 1, "Layer1")
         oLayer.CComponents.Add "Remarks", 100, "Column1"
      
      Case "DGR_GasSummary":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Type", 1, "Layer1")
         oLayer.CComponents.Add "Gas Type", 100, "Column1"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Data", 4, "Layer2")
         lWidCol1 = 18 '15
         lWidCol2 = 10 '15
         lWidCol3 = 12 '10
         lWidCol4 = 10
         lWidCol5 = 10
         lWidCol6 = 10
         lWidCol7 = 10
         lWidCol8 = 10
         lWidCol9 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8)
         With oLayer.CComponents
            .Add "Interval", lWidCol1, "Column1"
            .Add "Total Gas", lWidCol2, "Column2"
            .Add "C1", lWidCol3, "Column3"
            .Add "C2", lWidCol4, "Column4"
            .Add "C3", lWidCol5, "Column5"
            .Add "iC4", lWidCol6, "Column6"
            .Add "nC4", lWidCol7, "Column7"
            .Add "iC5", lWidCol8, "Column8"
            .Add "nC5", lWidCol9, "Column9"
         End With
         
      Case "DGR_GasSummaryRanged":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Type", 1, "Layer1")
         oLayer.CComponents.Add "Gas Type", 100, "Column1"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Data", 4, "Layer2")
         lWidCol1 = 17
         lWidCol2 = 11
         lWidCol3 = 15
         lWidCol4 = 14
         lWidCol5 = 11
         lWidCol6 = 9
         lWidCol7 = 9
         lWidCol8 = 7
         lWidCol9 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8)
         With oLayer.CComponents
            .Add "Interval", lWidCol1, "Column1"
            .Add "Total Gas", lWidCol2, "Column2"
            .Add "C1", lWidCol3, "Column3"
            .Add "C2", lWidCol4, "Column4"
            .Add "C3", lWidCol5, "Column5"
            .Add "iC4", lWidCol6, "Column6"
            .Add "nC4", lWidCol7, "Column7"
            .Add "iC5", lWidCol8, "Column8"
            .Add "nC5", lWidCol9, "Column9"
         End With
         
      Case "DGR_Calcimetry":
         stdFuncs.CReportObjects.Add sItemText, 50, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Calcimetry Data", 1, "Layer1")
         lWidCol1 = 40
         lWidCol2 = 30
         lWidCol3 = 100 - (lWidCol1 + lWidCol2)
         oLayer.CComponents.Add "Interval", lWidCol1, "Column1"
         oLayer.CComponents.Add "Calcite Range", lWidCol2, "Column2"
         oLayer.CComponents.Add "Dolomite Range", lWidCol3, "Column3"
         
      Case "DGR_CalcSummary":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_CalcSummary", 1, "Layer1")
         oLayer.CComponents.Add "Calcimetry Summary", 100, "Column1"
   
      Case "DGR_Remarks":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Remarks", 1, "Layer1")
         oLayer.CComponents.Add "Remarks", 100, "Column1"
      
      Case "DGR_Geologists":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Geologists", 1, "Layer1")
         oLayer.CComponents.Add "Geologists", 100, "Column1"
      
   End Select

   ReleaseObject oLayer
End Sub


Private Sub Objects_WELL(ByVal sItemKey As String, ByVal sItemText As String)
Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim lWidCol13 As Long, lWidCol14 As Long, lWidCol15 As Long, lWidCol16 As Long, lWidCol17 As Long, lWidCol18 As Long
Dim lWidCol19 As Long
Dim oLayer As PDSIReport.CLayer

   Select Case sItemKey
      Case "WELL_Diary":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 15: lWidCol2 = 10: lWidCol3 = 100 - (lWidCol1 + lWidCol2)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Diary", 1, "Layer1")
         oLayer.CComponents.Add "Date", lWidCol1, "Column1"
         oLayer.CComponents.Add "Event Time", lWidCol2, "Column2"
         oLayer.CComponents.Add "Event Description", lWidCol3, "Column3"
   
      Case "WELL_Operations":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 10: lWidCol2 = 15: lWidCol3 = 8: lWidCol4 = 10
         lWidCol5 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Daily Operations", 1, "Layer1")
         oLayer.CComponents.Add "Well ID", lWidCol1, "Column1"
         oLayer.CComponents.Add "Report Date", lWidCol2, "Column2"
         oLayer.CComponents.Add "Report #", lWidCol3, "Column3"
         oLayer.CComponents.Add "Midnight Depth", lWidCol4, "Column4"
         oLayer.CComponents.Add "24 Hour Summary", lWidCol5, "Column5"
   
      Case "WELL_GasSummary":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Type", 1, "Layer1")
         oLayer.CComponents.Add "Gas Type", 100, "Column1"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Gas Data", 4, "Layer2")
         lWidCol1 = 12
         lWidCol2 = 5
         lWidCol3 = 5
         lWidCol4 = 7
         lWidCol5 = 6
         lWidCol6 = 6
         lWidCol7 = 6
         lWidCol8 = 6
         lWidCol9 = 6
         lWidCol10 = 6
         lWidCol11 = 7
         lWidCol12 = 7
         lWidCol13 = 7
         lWidCol14 = 7
         lWidCol15 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9 + lWidCol10 + lWidCol11 + lWidCol12 + lWidCol13 + lWidCol14)
         With oLayer.CComponents
            .Add "Interval", lWidCol1, "Column01"
            .Add "Well ID", lWidCol2, "Column02"
            .Add "Total Gas", lWidCol3, "Column03"
            .Add "C1", lWidCol4, "Column04"
            .Add "C2", lWidCol5, "Column05"
            .Add "C3", lWidCol6, "Column06"
            .Add "iC4", lWidCol7, "Column07"
            .Add "nC4", lWidCol8, "Column08"
            .Add "iC5", lWidCol9, "Column09"
            .Add "nC5", lWidCol10, "Column10"
            .Add "C1/Ctot", lWidCol11, "Column11"
            .Add "C2/Ctot", lWidCol12, "Column12"
            .Add "C3/Ctot", lWidCol13, "Column13"
            .Add "C4/Ctot", lWidCol14, "Column14"
            .Add "C5/Ctot", lWidCol15, "Column15"
         End With
   
      Case "WELL_Intervals"
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Formation", 1, "Layer1")
         oLayer.CComponents.Add "Formation", 100, "Column1"
         
         lWidCol1 = 20
         lWidCol2 = 100 - (lWidCol1)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Interval", 1, "Layer2")
         oLayer.CComponents.Add "Interval Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Interval", lWidCol2, "Column2"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("ROP Range", 1, "Layer3")
         oLayer.CComponents.Add "ROP (Range) Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "ROP (Range)", lWidCol2, "Column2"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("ROP Average", 1, "Layer4")
         oLayer.CComponents.Add "ROP Average Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "ROP Average", lWidCol2, "Column2"
      
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lithology", 4, "Layer5")
         oLayer.CComponents.Add "Lithology", 100, "Column1"
   
      Case "WELL_HydrocarbonShows":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("DGR_Fluorescence", 1, "Layer1")
         oLayer.CComponents.Add "Hydrocarbon Fluorescence", 100, "Column1"
   
      Case "WELL_MudWater":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Mud Data", 1, "Layer1")
         lWidCol1 = 10
         lWidCol2 = 18
         lWidCol3 = 7
         lWidCol4 = 7
         lWidCol5 = 7
         lWidCol6 = 7
         lWidCol7 = 6
         lWidCol8 = 5
         lWidCol9 = 5
         lWidCol10 = 7
         lWidCol11 = 5
         lWidCol12 = 5
         lWidCol13 = 5
         lWidCol14 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9 + lWidCol10)
         lWidCol14 = lWidCol14 - (lWidCol11 + lWidCol12 + lWidCol13)
         
         With oLayer.CComponents
            .Add "Date", lWidCol1, "Column01"
            .Add "Mud Type", lWidCol2, "Column02"
            .Add "Mud Weight", lWidCol3, "Column03"
            .Add "Funnel Viscosity", lWidCol4, "Column04"
            .Add "Fluid_Loss", lWidCol5, "Column05"
            .Add "Plastic Viscosity", lWidCol6, "Column06"
            .Add "Yield Point", lWidCol7, "Column07"
            .Add "Solids %", lWidCol8, "Column08"
            
            .Add "pH", lWidCol9, "Column09"
            .Add "Chlorides", lWidCol10, "Column10"
            .Add "KCL %", lWidCol11, "Column11"
            .Add "HGS %", lWidCol12, "Column12"
            .Add "Oil %", lWidCol13, "Column13"
            .Add "Water %", lWidCol14, "Column14"
         End With
   
      Case "WELL_MudOil":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Mud Data", 1, "Layer1")
         lWidCol1 = 9
         lWidCol2 = 15
         lWidCol3 = 7
         lWidCol4 = 7
         lWidCol5 = 7
         lWidCol6 = 7
         lWidCol7 = 6
         lWidCol8 = 5
         lWidCol9 = 8
         lWidCol10 = 8
         lWidCol11 = 7
         lWidCol12 = 7
         lWidCol13 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9 + lWidCol10)
         lWidCol13 = lWidCol13 - (lWidCol11 + lWidCol12)
         
         With oLayer.CComponents
            .Add "Date", lWidCol1, "Column01"
            .Add "Mud Type", lWidCol2, "Column02"
            .Add "Mud Weight", lWidCol3, "Column03"
            .Add "Funnel Viscosity", lWidCol4, "Column04"
            .Add "Fluid_Loss", lWidCol5, "Column05"
            .Add "Plastic Viscosity", lWidCol6, "Column06"
            .Add "Yield Point", lWidCol7, "Column07"
            .Add "Solids %", lWidCol8, "Column08"
            
            .Add "Electrical Stability", lWidCol9, "Column09"
            .Add "Ester: WaterRatio", lWidCol10, "Column10"
            .Add "Water Phase Sal", lWidCol11, "Column11"
            .Add "Water Phase CaCl2", lWidCol12, "Column12"
            .Add "Hot Mud Weight", lWidCol13, "Column13"
         End With
   
      Case "WELL_BitRecord":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Bit Record", 1, "Layer1")
         lWidCol1 = 6
         lWidCol2 = 5
         lWidCol3 = 5
         lWidCol4 = 5
         lWidCol5 = 5
         lWidCol6 = 5
         lWidCol7 = 5
         lWidCol8 = 4
         lWidCol9 = 5
         lWidCol10 = 5
         lWidCol11 = 5
         lWidCol12 = 5
         lWidCol13 = 5
         lWidCol14 = 5
         lWidCol15 = 5
         lWidCol16 = 5
         lWidCol17 = 5
         lWidCol18 = 5
         
         lWidCol19 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9 + lWidCol10)
         lWidCol19 = lWidCol19 - (lWidCol11 + lWidCol12 + lWidCol13 + lWidCol14 + lWidCol15 + lWidCol16 + lWidCol17 + lWidCol18)
         
         With oLayer.CComponents
            .Add "Date", lWidCol1, "Column01"
            .Add "Bit Number", lWidCol2, "Column02"
            .Add "Bit Size", lWidCol3, "Column03"
            .Add "Manufacturer", lWidCol4, "Column04"
            .Add "Bit Type", lWidCol5, "Column05"
            .Add "Bit Name", lWidCol6, "Column06"
            .Add "IDAC Bit Code", lWidCol7, "Column07"
            .Add "Jets", lWidCol8, "Column08"
            .Add "Depth In", lWidCol9, "Column09"
            .Add "Depth Out", lWidCol10, "Column10"
            .Add "Range", lWidCol11, "Column11"
            .Add "Bit Hours", lWidCol12, "Column12"
            .Add "ROP", lWidCol13, "Column13"
            .Add "WOB", lWidCol14, "Column14"
            .Add "Torque", lWidCol15, "Column15"
            .Add "Flow Rate", lWidCol16, "Column16"
            .Add "SPP", lWidCol17, "Column17"
            .Add "IADC Bit Grading", lWidCol18, "Column18"
            .Add "Remarks", lWidCol19, "Column19"
         End With
   
      Case "WELL_BitRecordRange":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Bit Record", 1, "Layer1")
         lWidCol1 = 6
         lWidCol2 = 5
         lWidCol3 = 5
         lWidCol4 = 5
         lWidCol5 = 5
         lWidCol6 = 5
         lWidCol7 = 5
         lWidCol8 = 4
         lWidCol9 = 5
         lWidCol10 = 5
         lWidCol11 = 5
         lWidCol12 = 4
         lWidCol13 = 4
         lWidCol14 = 5
         lWidCol15 = 5
         lWidCol16 = 7
         lWidCol17 = 5
         lWidCol18 = 5
         
         lWidCol19 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9 + lWidCol10)
         lWidCol19 = lWidCol19 - (lWidCol11 + lWidCol12 + lWidCol13 + lWidCol14 + lWidCol15 + lWidCol16 + lWidCol17 + lWidCol18)
         
         With oLayer.CComponents
            .Add "Date", lWidCol1, "Column01"
            .Add "Bit Number", lWidCol2, "Column02"
            .Add "Bit Size", lWidCol3, "Column03"
            .Add "Manufacturer", lWidCol4, "Column04"
            .Add "Bit Type", lWidCol5, "Column05"
            .Add "Bit Name", lWidCol6, "Column06"
            .Add "IDAC Bit Code", lWidCol7, "Column07"
            .Add "Jets", lWidCol8, "Column08"
            .Add "Depth In", lWidCol9, "Column09"
            .Add "Depth Out", lWidCol10, "Column10"
            .Add "Range", lWidCol11, "Column11"
            .Add "Bit Hours", lWidCol12, "Column12"
            .Add "Min/Rax ROP", lWidCol13, "Column13"
            .Add "Min/Rax WOB", lWidCol14, "Column14"
            .Add "Min/Rax Torque", lWidCol15, "Column15"
            .Add "Min/Rax Flow Rate", lWidCol16, "Column16"
            .Add "Min/Rax SPP", lWidCol17, "Column17"
            .Add "IADC Bit Grading", lWidCol18, "Column18"
            .Add "Remarks", lWidCol19, "Column19"
         End With
      
      Case "WELL_BottomHoleLocation"
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 25
         lWidCol2 = 25
         lWidCol3 = 25
         lWidCol4 = 100 - (lWidCol1 + lWidCol2 + lWidCol3)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Latitude / Northing", 1, "Layer1")
         oLayer.CComponents.Add "Latitude Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Latitude", lWidCol2, "Column2"
         oLayer.CComponents.Add "Northing Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Northing", lWidCol4, "Column4"
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Longitude / Easting", 1, "Layer2")
         oLayer.CComponents.Add "Longitude Caption", lWidCol1, "Column1"
         oLayer.CComponents.Add "Longitude", lWidCol2, "Column2"
         oLayer.CComponents.Add "Easting Caption", lWidCol3, "Column3"
         oLayer.CComponents.Add "Easting", lWidCol4, "Column4"
         
   End Select

   ReleaseObject oLayer
End Sub


Private Sub Objects_LWD(ByVal sItemKey As String, ByVal sItemText As String)
Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim oLayer As PDSIReport.CLayer

   Select Case sItemKey
      Case "LWD_Hole":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         lWidCol1 = 12: lWidCol2 = 12: lWidCol3 = 12: lWidCol4 = 12
         lWidCol5 = 12: lWidCol6 = 12: lWidCol7 = 14
         lWidCol8 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7)
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("LWDHoleData", 1, "Layer01")
         oLayer.CComponents.Add "Hole Size", lWidCol1, "Column1"
         oLayer.CComponents.Add "Inclination Start", lWidCol2, "Column2"
         oLayer.CComponents.Add "Inclination End", lWidCol3, "Column3"
         oLayer.CComponents.Add "Azimuth Start", lWidCol4, "Column4"
         oLayer.CComponents.Add "Azimuth End", lWidCol4, "Column5"
         oLayer.CComponents.Add "Pip Tag Depth", lWidCol4, "Column6"
         oLayer.CComponents.Add "Casing Shoe Depth", lWidCol4, "Column7"
         oLayer.CComponents.Add "Max BHT", lWidCol4, "Column8"
      
      Case "LWD_Drilling":
         lWidCol1 = 17: lWidCol2 = 16: lWidCol3 = 16: lWidCol4 = 17: lWidCol5 = 16
         lWidCol6 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5)
         
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("LWDDrilling", 1, "Layer1")
         oLayer.CComponents.Add "Drilled", lWidCol1, "Column1"
         oLayer.CComponents.Add "Average ROP", lWidCol2, "Column2"
         oLayer.CComponents.Add "Average WOB", lWidCol3, "Column3"
         oLayer.CComponents.Add "Average Torque", lWidCol4, "Column4"
         oLayer.CComponents.Add "Average Flow Rate", lWidCol4, "Column5"
         oLayer.CComponents.Add "Average Stand Pipe Pressure", lWidCol4, "Column6"
      
      Case "LWD_Bit":
         lWidCol1 = 6: lWidCol2 = 19: lWidCol3 = 15: lWidCol4 = 6
         lWidCol5 = 10: lWidCol6 = 10: lWidCol7 = 10
         lWidCol8 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7)
         
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("LWDBitData", 1, "Layer1")
         oLayer.CComponents.Add "Bit Run #", lWidCol1, "Column1"
         oLayer.CComponents.Add "Manufacturer", lWidCol2, "Column2"
         oLayer.CComponents.Add "Bit Type", lWidCol3, "Column3"
         oLayer.CComponents.Add "Number of Jets", lWidCol4, "Column4"
         oLayer.CComponents.Add "Depth In", lWidCol5, "Column5"
         oLayer.CComponents.Add "Depth Out", lWidCol6, "Column6"
         oLayer.CComponents.Add "Drilled", lWidCol7, "Column7"
         oLayer.CComponents.Add "Bit Condition", lWidCol8, "Column8"
      
      Case "LWD_MudWater":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Mud Data", 1, "Layer1")
         lWidCol1 = 15
         lWidCol2 = 9
         lWidCol3 = 9
         lWidCol4 = 10
         lWidCol5 = 6
         lWidCol6 = 6
         lWidCol7 = 15
         lWidCol8 = 15
         lWidCol9 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8)
         
         With oLayer.CComponents
            .Add "Mud Name", lWidCol1, "Column01"
            .Add "Mud Weight", lWidCol2, "Column02"
            .Add "Viscosity", lWidCol3, "Column03"
            .Add "Chlorides", lWidCol4, "Column04"
            .Add "Solids %", lWidCol5, "Column05"
            .Add "KCL", lWidCol6, "Column06"
            .Add "Rmf", lWidCol7, "Column07"
            .Add "Rm", lWidCol8, "Column08"
            .Add "Rmc", lWidCol9, "Column09"
         End With
      
      Case "LWD_MudOil":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Mud Data", 1, "Layer1")
         lWidCol1 = 15
         lWidCol2 = 10
         lWidCol3 = 10
         lWidCol4 = 10
         lWidCol5 = 10
         lWidCol6 = 10
         lWidCol7 = 15
         lWidCol8 = 10
         lWidCol9 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8)
         
         With oLayer.CComponents
            .Add "Mud Name", lWidCol1, "Column01"
            .Add "Mud Weight", lWidCol2, "Column02"
            .Add "Viscosity", lWidCol3, "Column03"
            .Add "Solids %", lWidCol4, "Column04"
            .Add "Electrical Stability", lWidCol5, "Column05"
            .Add "Water Phase Sal", lWidCol6, "Column06"
            .Add "Ester Water Ratio", lWidCol7, "Column07"
            .Add "CaCl2", lWidCol8, "Column08"
            .Add "Hot Mud Weight", lWidCol9, "Column09"
         End With
      
      Case "LWD_Telemetry":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Telemetry", 1, "Layer1")
         
         lWidCol1 = 20
         lWidCol2 = 14
         lWidCol3 = 14
         lWidCol4 = 14
         lWidCol5 = 14
         lWidCol6 = 12
         lWidCol7 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6)
         
         With oLayer.CComponents
            .Add "Telemetry Type", lWidCol1, "Column01"
            .Add "Pulser Power", lWidCol2, "Column02"
            .Add "Tool Power", lWidCol3, "Column03"
            .Add "Pulser Frequency", lWidCol4, "Column04"
            .Add "Telemetry Rate", lWidCol5, "Column05"
            .Add "Pulser Amp hrs In", lWidCol6, "Column06"
            .Add "Pulser Amp hrs Out", lWidCol7, "Column07"
         End With
      
      Case "LWD_TelemetryBattery":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Telemetry Battery", 1, "Layer1")
         
         lWidCol1 = 12
         lWidCol2 = 10
         lWidCol3 = 10
         lWidCol4 = 8
         lWidCol5 = 10
         lWidCol6 = 11
         lWidCol7 = 11
         lWidCol8 = 9
         lWidCol9 = 9
         lWidCol10 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9)
         
         With oLayer.CComponents
            .Add "Tool Battery Type", lWidCol1, "Column01"
            .Add "Tool Battery Amp hrs In", lWidCol2, "Column02"
            .Add "Tool Battery Amp hrs Out", lWidCol3, "Column03"
            .Add "Tool Memory", lWidCol4, "Column04"
            .Add "Start Time Delay", lWidCol5, "Column05"
            .Add "Minimum Flow Rate", lWidCol6, "Column06"
            .Add "Expected Flow", lWidCol7, "Column07"
            .Add "Pressure Drop", lWidCol8, "Column08"
            .Add "Restrictor Size", lWidCol9, "Column09"
            .Add "Maximum Expected ROP", lWidCol10, "Column10"
         End With
      
      Case "LWD_Tool":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Tool Data", 1, "Layer1")
      
         lWidCol1 = 9
         lWidCol2 = 19
         lWidCol3 = 16
         lWidCol4 = 16
         lWidCol5 = 16
         lWidCol6 = 10
         lWidCol7 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6)
         
         With oLayer.CComponents
            .Add "Failure Name", lWidCol1, "Column01"
            .Add "Tool Name", lWidCol2, "Column2"
            .Add "Tool Tool", lWidCol3, "Column03"
            .Add "Tool Serial No", lWidCol4, "Column04"
            .Add "Distance To Bit", lWidCol5, "Column05"
            .Add "Data Rate", lWidCol6, "Column06"
            .Add "Data Density", lWidCol7, "Column07"
         End With
      
      Case "LWD_Acquisition":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Acquisition", 1, "Layer1")
      
         lWidCol1 = 20
         lWidCol2 = 10
         lWidCol3 = 10
         lWidCol4 = 10
         lWidCol5 = 10
         lWidCol6 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5)
         
         With oLayer.CComponents
            .Add "Tool Name", lWidCol1, "Column01"
            .Add "Start Depth", lWidCol2, "Column2"
            .Add "End Depth", lWidCol3, "Column03"
            .Add "Interval", lWidCol4, "Column04"
            .Add "Data Quality", lWidCol5, "Column05"
            .Add "Comments", lWidCol6, "Column06"
         End With
      
      Case "LWD_Operations":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Tool Data", 1, "Layer1")
      
         lWidCol1 = 11
         lWidCol2 = 6
         lWidCol3 = 6
         lWidCol4 = 9
         lWidCol5 = 19
         lWidCol6 = 19
         lWidCol7 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6)
         
         With oLayer.CComponents
            .Add "Date", lWidCol1, "Column01"
            .Add "Time From", lWidCol2, "Column2"
            .Add "Time To", lWidCol3, "Column03"
            .Add "Elapsed Time", lWidCol4, "Column04"
            .Add "Code", lWidCol5, "Column05"
            .Add "Event", lWidCol6, "Column06"
            .Add "Description", lWidCol7, "Column07"
         End With
      
      Case "LWD_RunData":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Run No", 1, "Layer1")
         With oLayer.CComponents
            .Add "Run Number Caption", 15, "Column01"
            .Add "Run Number", 40, "Column2"
            .Add "Service Company Run Number Caption", 25, "Column03"
            .Add "Service Company Run Number", 20, "Column04"
         End With
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Engineer / Service Co", 3, "Layer2")
         With oLayer.CComponents
            .Add "Engineer(s) Caption", 15, "Column01"
            .Add "Engineer(s)", 40, "Column2"
            .Add "Service Company Caption", 25, "Column03"
            .Add "Service Company ", 20, "Column04"
         End With
      
      Case "LWD_TimeAnalysis":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Date In/Out", 1, "Layer1")
         With oLayer.CComponents
            .Add "Date / Time In Hole Caption", 20, "Column01"
            .Add "Date / Time In Hole", 30, "Column2"
            .Add "Date / Time Out of Hole Caption", 20, "Column03"
            .Add "Date / Time Out of Hole", 30, "Column04"
         End With
         
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Total Times", 3, "Layer2")
      
         lWidCol1 = 14
         lWidCol2 = 15
         lWidCol3 = 15
         lWidCol4 = 14
         lWidCol5 = 14
         lWidCol6 = 14
         lWidCol7 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6)
         
         With oLayer.CComponents
            .Add "Total Time In Hole", lWidCol1, "Column01"
            .Add "Total Drilling Time", lWidCol2, "Column2"
            .Add "Total Wiping Time", lWidCol3, "Column03"
            .Add "Total Trip Time", lWidCol4, "Column04"
            .Add "Total Pump Time", lWidCol5, "Column05"
            .Add "Total Down Time", lWidCol6, "Column06"
            .Add "Total Lost Time", lWidCol7, "Column07"
         End With
      
   End Select

   ReleaseObject oLayer
End Sub


Private Sub Objects_LESN(ByVal sItemKey As String, ByVal sItemText As String)
Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim oLayer As PDSIReport.CLayer

   Select Case sItemKey
      Case "LESN_Formation":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lessons", 1, "Layer1")
      
         lWidCol1 = 5
         lWidCol2 = 5
         lWidCol3 = 10
         lWidCol4 = 8
         lWidCol5 = 6
         lWidCol6 = 14
         lWidCol7 = 14
         lWidCol8 = 13
         lWidCol9 = 13
         lWidCol10 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9)
         
         With oLayer.CComponents
            .Add "Title", lWidCol1, "Column01"
            .Add "Status", lWidCol2, "Column2"
            .Add "Well Name", lWidCol3, "Column03"
            .Add "Date", lWidCol4, "Column04"
            .Add "Depth", lWidCol5, "Column05"
            .Add "Problem Description", lWidCol6, "Column06"
            .Add "Immediate Cause", lWidCol7, "Column07"
            .Add "Root Cause", lWidCol8, "Column08"
            .Add "Solution Applied", lWidCol9, "Column09"
            .Add "Follow up Results", lWidCol10, "Column10"
         End With
      
      Case "LESN_Category":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lessons", 1, "Layer1")
      
         lWidCol1 = 10
         lWidCol2 = 20
         lWidCol3 = 100 - (lWidCol1 + lWidCol2)
         
         With oLayer.CComponents
            .Add "Status", lWidCol1, "Column01"
            .Add "Caption", lWidCol2, "Column02"
            .Add "Lesson Data", lWidCol3, "Column03"
         End With
      
   End Select

   ReleaseObject oLayer
End Sub


Private Sub Objects_DISC(ByVal sItemKey As String, ByVal sItemText As String)
Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim oLayer As PDSIReport.CLayer

   Select Case sItemKey
      Case "LESN_Formation":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lessons", 1, "Layer1")
      
         lWidCol1 = 5
         lWidCol2 = 5
         lWidCol3 = 10
         lWidCol4 = 8
         lWidCol5 = 6
         lWidCol6 = 14
         lWidCol7 = 14
         lWidCol8 = 13
         lWidCol9 = 13
         lWidCol10 = 100 - (lWidCol1 + lWidCol2 + lWidCol3 + lWidCol4 + lWidCol5 + lWidCol6 + lWidCol7 + lWidCol8 + lWidCol9)
         
         With oLayer.CComponents
            .Add "Title", lWidCol1, "Column01"
            .Add "Status", lWidCol2, "Column2"
            .Add "Well Name", lWidCol3, "Column03"
            .Add "Date", lWidCol4, "Column04"
            .Add "Depth", lWidCol5, "Column05"
            .Add "Problem Description", lWidCol6, "Column06"
            .Add "Immediate Cause", lWidCol7, "Column07"
            .Add "Root Cause", lWidCol8, "Column08"
            .Add "Solution Applied", lWidCol9, "Column09"
            .Add "Follow up Results", lWidCol10, "Column10"
         End With
      
      Case "LESN_Category":
         stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
         Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Lessons", 1, "Layer1")
      
         lWidCol1 = 10
         lWidCol2 = 20
         lWidCol3 = 100 - (lWidCol1 + lWidCol2)
         
         With oLayer.CComponents
            .Add "Status", lWidCol1, "Column01"
            .Add "Caption", lWidCol2, "Column02"
            .Add "Lesson Data", lWidCol3, "Column03"
         End With
      
   End Select

   ReleaseObject oLayer
End Sub


Private Sub CreateCustomObject()
Dim oCurNode As MSComctlLib.Node
Dim oNode As MSComctlLib.Node
   
Dim oItem As MSComctlLib.Node
Dim oLayer As PDSIReport.CLayer

Dim oParent As MSComctlLib.Node

Dim dtDateTime As Date
Dim sKey As String

Dim lWidCol1 As Long, lWidCol2 As Long, lWidCol3 As Long, lWidCol4 As Long, lWidCol5 As Long, lWidCol6 As Long
Dim lWidCol7 As Long, lWidCol8 As Long, lWidCol9 As Long, lWidCol10 As Long, lWidCol11 As Long, lWidCol12 As Long
Dim lWidCol13 As Long, lWidCol14 As Long, lWidCol15 As Long, lWidCol16 As Long, lWidCol17 As Long, lWidCol18 As Long
Dim lWidCol19 As Long
Dim sItemText As String
Dim sItemKey As String


'   If (tvwSections.SelectedItem Is Nothing) Then
'      Exit Sub
'   End If
'
'   Set oItem = tvwSections.SelectedItem
'
'   If oItem.ForeColor = vbGrayText Then
'      Exit Sub
'   End If
   
   'Build my custom object
   sItemText = "Custom object"
   sItemKey = "Custom_" & CreateGUID         'Unique
   
   'Add it to the tree
   On Error GoTo err_handler
   Set oCurNode = tvwReport.SelectedItem

   On Error Resume Next
   Set oNode = Nothing
   
   
   If Not (oCurNode Is Nothing) Then
      If oCurNode.Key = "DOCROOT" Then
         Set oNode = tvwReport.Nodes.Add(oCurNode, tvwChild, sItemKey, sItemText)
      Else
'         If Not (oParent Is Nothing) Then
'            Set oNode = tvwReport.Nodes.Add(oParent, tvwChild, oItem.Key, oItem.Text)
'         Else
            Set oNode = tvwReport.Nodes.Add(oCurNode, tvwNext, sItemKey, sItemText)
'         End If
      End If
   Else
      Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sItemKey, sItemText)
   End If
  

   If oNode Is Nothing Then
      'GoTo TryNextOne
   Else
      oNode.EnsureVisible
      'oNode.Selected = True
      If Left$(oNode.Key, 5) = "DISC_" Then
         oNode.Image = "imgScroll"
      ElseIf Left$(oNode.Key, 4) = "HDR_" Then
         oNode.Image = "imgHeader"
      ElseIf oNode.Key = "Table_Of_Contents" Then
         oNode.Image = "imgTableContents"
      ElseIf oNode.Key = "Table_Of_Figures" Then
         oNode.Image = "imgTableContents"
      Else
         oNode.Image = "imgData"    'Need to create graphic for custom object and use here...
      End If
   End If
   Set oCurNode = oNode


'   sItemText = oItem.Text
'   sItemKey = oItem.Key
   On Error GoTo err_handler
   
   If Left$(sItemKey, 7) = "Custom_" Then
      stdFuncs.CReportObjects.Add sItemText, 100, True, sItemKey
'      Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Latitude / Seismic", 1, "Layer1")
'      oLayer.CComponents.Add "Latitude Caption", 20, "Column1"
'      oLayer.CComponents.Add "Latitude", 25, "Column2"
'      oLayer.CComponents.Add "Seismic Caption", 20, "Column3"
'      oLayer.CComponents.Add "Seismic", 35, "Column4"
'
'      Set oLayer = stdFuncs.CReportObjects(sItemKey).CLayers.Add("Longitude / Rig", 1, "Layer2")
'      oLayer.CComponents.Add "Longitude Caption", 20, "Column1"
'      oLayer.CComponents.Add "Longitude", 25, "Column2"
'      oLayer.CComponents.Add "Rig Caption", 20, "Column3"
'      oLayer.CComponents.Add "Rig", 35, "Column4"
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

