VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAllowUpdate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Lookup Update Confirmation"
   ClientHeight    =   4680
   ClientLeft      =   4665
   ClientTop       =   3630
   ClientWidth     =   7590
   Icon            =   "frmAllowUpdate.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4680
   ScaleWidth      =   7590
   ShowInTaskbar   =   0   'False
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdInsert 
      Caption         =   "Insert as New"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6165
      TabIndex        =   4
      Top             =   4080
      WhatsThisHelpID =   3024
      Width           =   1260
   End
   Begin MSComctlLib.ListView lvwCompare 
      Height          =   2460
      Left            =   0
      TabIndex        =   7
      Top             =   1455
      WhatsThisHelpID =   3025
      Width           =   7560
      _ExtentX        =   13335
      _ExtentY        =   4339
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Key             =   "FIELD"
         Text            =   "Field Name"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Key             =   "DB"
         Text            =   "Currently in Database"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Key             =   "XML"
         Text            =   "Importing from XML"
         Object.Width           =   2540
      EndProperty
   End
   Begin VB.CommandButton cmdNo2All 
      Caption         =   "No to All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4668
      TabIndex        =   3
      Top             =   4080
      WhatsThisHelpID =   3026
      Width           =   1260
   End
   Begin VB.CommandButton cmdYes 
      Caption         =   "Yes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   165
      TabIndex        =   1
      Top             =   4080
      WhatsThisHelpID =   3027
      Width           =   1260
   End
   Begin VB.CommandButton cmdNo 
      Caption         =   "No"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3172
      TabIndex        =   0
      Top             =   4080
      WhatsThisHelpID =   3028
      Width           =   1260
   End
   Begin VB.CommandButton cmdYes2All 
      Caption         =   "Yes to All"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1676
      TabIndex        =   2
      Top             =   4080
      WhatsThisHelpID =   3029
      Width           =   1260
   End
   Begin VB.Label lblTable 
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1605
      TabIndex        =   6
      Top             =   390
      Width           =   5460
   End
   Begin VB.Image Image1 
      Height          =   825
      Left            =   195
      Picture         =   "frmAllowUpdate.frx":030A
      Top             =   300
      Width           =   825
   End
   Begin VB.Label Label1 
      Caption         =   "Do you want to overwrite the current lookup with this one?"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1650
      TabIndex        =   5
      Top             =   780
      Width           =   5535
   End
   Begin VB.Image Image2 
      Height          =   1470
      Left            =   0
      Picture         =   "frmAllowUpdate.frx":2764
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1395
   End
End
Attribute VB_Name = "frmAllowUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mstrTableName As String

'=========================================================================
'cmdInsert_Click
'=========================================================================
Private Sub cmdInsert_Click()
    'Indicate result of this row comparison
    modMain.blnAllowThisUpdate = False
    
    'Indicate that row is to be inserted
    blnSpecialCaseInsert = True
    
    'Close form
    Unload Me
End Sub

'=========================================================================
'cmdNo_Click
'=========================================================================
Private Sub cmdNo_Click()
    'Indicate result of this row comparison
    modMain.blnAllowThisUpdate = False
    
    'Close form
    Unload Me
End Sub


'=========================================================================
'cmdNo2All_Click
'=========================================================================
Private Sub cmdNo2All_Click()
    'Uncheck the allow updates
    frmImport.chkAllowUpdates2LU.Value = vbUnchecked
    
    'Indicate result of this row comparison
    modMain.blnAllowThisUpdate = False
    
    'Close form
    Unload Me
End Sub


'=========================================================================
'cmdYes_Click
'=========================================================================
Private Sub cmdYes_Click()
    'Indicate result of this row comparison
    modMain.blnAllowThisUpdate = True
    
    'Close form
    Unload Me
End Sub


'=========================================================================
'cmdYes2All_Click
'=========================================================================
Private Sub cmdYes2All_Click()
    'Set the always update flag
    modMain.blnAlwaysUpdate = True
    
    'Indicate result of this row comparison
    modMain.blnAllowThisUpdate = True
    
    'Close form
    Unload Me
End Sub


'=========================================================================
'SetTableText
'=========================================================================
Public Sub SetTableText(ByVal strTableName As String)
    'Display the table name
    lblTable.Caption = "Lookup table: " & strTableName
    
    'Set the global variable
    mstrTableName = strTableName
    
    'Enable the Insert button (or disable it)
    EnableInsert
End Sub


'=========================================================================
'Form_Load
'=========================================================================
Private Sub Form_Load()
Dim intWidth As Integer
    'Make the mouse cursor an arrow (default)
    Screen.MousePointer = vbDefault
    
    'Evenly divide the remaining width between the DB and XML columns
    intWidth = lvwCompare.Width - lvwCompare.ColumnHeaders.Item(1).Width
    If intWidth > 0 Then intWidth = intWidth / 2
    lvwCompare.ColumnHeaders.Item(2).Width = intWidth
    lvwCompare.ColumnHeaders.Item(3).Width = intWidth
    
    
    'Enable the Insert button (or disable it)
    EnableInsert
    
    'Populate the list view
    PopulateList
    
    'Set the default button to 'No'
    cmdNo.Default = True
    cmdNo.TabIndex = 0
End Sub


'=========================================================================
'PopulateList
'=========================================================================
Private Sub PopulateList()
Dim intCount As Integer
On Error Resume Next
    For intCount = 1 To modMain.colFieldNames.Count
        'Add the information to the list's columns
        lvwCompare.ListItems.Add intCount, , modMain.colFieldNames.Item(intCount)
        lvwCompare.ListItems.Item(intCount).SubItems(1) = modMain.colDBValues.Item(intCount)
        lvwCompare.ListItems.Item(intCount).SubItems(2) = modMain.colXMLValues.Item(intCount)
        
        'Highlight clearly which rows are different
        If modMain.colDBValues.Item(intCount) <> modMain.colXMLValues.Item(intCount) Then
            lvwCompare.ListItems.Item(intCount).ForeColor = vbRed
            lvwCompare.ListItems.Item(intCount).Bold = True
            lvwCompare.ListItems.Item(intCount).ListSubItems.Item(1).Bold = True
            lvwCompare.ListItems.Item(intCount).ListSubItems.Item(2).Bold = True
        End If
    Next
End Sub


'=========================================================================
'EnableInsert
'Desc: The Insert button is only enabled and shown under special
'circumstances. This subroutine will hide or show the button and also
'move all the other buttons to sit nicely on the form dynamically.
'=========================================================================
Private Sub EnableInsert()
Dim blnEnableButton As Boolean

    'Is this the Basins table?
    If mstrTableName = "LU_Basins" Then
        If modImpExp.IsBasinNameMatch Then
            'Don't offer to reinsert if the names match
            'or duplicates can appear.
            blnEnableButton = False
        Else
            blnEnableButton = True
        End If
    Else
        blnEnableButton = False
    End If
    
    
     'Enable the Insert button *SPECIAL CASE*
    If blnEnableButton Then
        cmdInsert.Enabled = True
        blnSpecialCaseInsert = False
        cmdInsert.Visible = True
        cmdYes.Left = 180
        MsgBox "Important action is required." & vbCrLf & _
        "Possible Basin conflict found. If new Basin then suggested action is 'Insert as New'.", vbInformation, "Important Basin Difference"
    Else
        'Disable the Insert button and set insert flag to off
        cmdInsert.Enabled = False
        blnSpecialCaseInsert = False
        cmdInsert.Visible = False
        cmdYes.Left = 800
    End If
    
    'Move all the buttons dynamically to the correct position
    cmdYes2All.Left = cmdYes.Left + 1496
    cmdNo.Left = cmdYes2All.Left + 1496
    cmdNo2All.Left = cmdNo.Left + 1496
End Sub


