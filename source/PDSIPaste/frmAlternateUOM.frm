VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmAlternateUOM 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Alternate UOM"
   ClientHeight    =   8250
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6240
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   86
   Icon            =   "frmAlternateUOM.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   6240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ListView lvwUOM 
      Height          =   6465
      Left            =   90
      TabIndex        =   3
      Top             =   1200
      Width           =   6045
      _ExtentX        =   10663
      _ExtentY        =   11404
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3210
      TabIndex        =   1
      Top             =   7800
      Width           =   1245
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1860
      TabIndex        =   0
      Top             =   7800
      Width           =   1245
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Alternate Unit:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   210
      TabIndex        =   8
      Top             =   720
      Width           =   2025
   End
   Begin VB.Label lblAltUnit 
      BackStyle       =   0  'Transparent
      Caption         =   "Unit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2340
      TabIndex        =   7
      Top             =   720
      Width           =   3705
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "R-WEB Display Unit:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   210
      TabIndex        =   6
      Top             =   450
      Width           =   2025
   End
   Begin VB.Label lblDisplayUnit 
      BackStyle       =   0  'Transparent
      Caption         =   "Unit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2340
      TabIndex        =   5
      Top             =   450
      Width           =   3705
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Measurement Category:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   210
      TabIndex        =   4
      Top             =   180
      Width           =   2025
   End
   Begin VB.Label lblCategory 
      BackStyle       =   0  'Transparent
      Caption         =   "Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2340
      TabIndex        =   2
      Top             =   180
      Width           =   3705
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H80000010&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   1005
      Left            =   90
      Shape           =   4  'Rounded Rectangle
      Top             =   90
      Width           =   6045
   End
End
Attribute VB_Name = "frmAlternateUOM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bReturnOK As Boolean
Public sAltUOM As String
Public sDisplayUOM As String
Dim sCategory As String


Private Sub btnCancel_Click()
   bReturnOK = False
   Unload Me
End Sub

Private Sub btnOK_Click()
   bReturnOK = True
   If Not (lvwUOM.SelectedItem Is Nothing) Then
      sAltUOM = lvwUOM.SelectedItem.Text ' (lvwUOM.sListIndex)
   End If
   Unload Me
End Sub

Private Sub Form_Load()
   bReturnOK = False
   'sAltUOM = ""
End Sub





Public Sub LoadUOMList(ByVal sTable As String, ByVal sField As String)
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim lCategoryID As Long
Dim li As ListItem
Dim oColHeader As MSComctlLib.ColumnHeader

   'On Error GoTo 0 'calling application will handle errors
  
   On Error GoTo err_handler
  
   Screen.MousePointer = vbHourglass
   
   lvwUOM.ListItems.Clear
   lvwUOM.FullRowSelect = True
   lvwUOM.HideSelection = False
   lvwUOM.View = lvwReport
   
   Set oColHeader = lvwUOM.ColumnHeaders.Add(, , "Unit")
   Set oColHeader = lvwUOM.ColumnHeaders.Add(, , "Description")
   lvwUOM.ColumnHeaders(2).Width = lvwUOM.Width - lvwUOM.ColumnHeaders(1).Width
   
   RWEB_Open
  
   'load tables and fields  recordset
   sSQL = "SELECT Unit_Cat_Id, InternalUnits_Id "
   sSQL = sSQL & " FROM  tbl_Unit_Conversions "
   sSQL = sSQL & " WHERE TableName='" & sTable & "' "
   sSQL = sSQL & " AND FieldName='" & sField & "'"
    
   Set rs = New ADODB.Recordset
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.RecordCount = 0 Then
      GoTo exit_sub
'      Err.Raise Number:=(601 + vbObjectError), _
'         Description:="Reference table tbl_Unit_Conversions is empty."
   End If
  
   If IsNull(rs.Fields("InternalUnits_Id").Value) Then
'      Err.Raise Number:=(690 + vbObjectError), _
'         Description:="Internal storage unit is undefined."
   End If
  
   'lCategoryID = rs_Tables.Fields("InternalUnits_Id").Value
   lCategoryID = rs.Fields("Unit_Cat_Id").Value
  
   'Get Category Name
   sSQL = "SELECT Unit_Cat_Name FROM LU_Unit_Categories "
   sSQL = sSQL & " WHERE Unit_Cat_Id=" & lCategoryID
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
  
   If rs.RecordCount > 0 Then
      If Not IsNull(rs.Fields(0).Value) Then
         sCategory = rs.Fields(0).Value
      End If
   End If
  
  
   'Get list of units for Unit Category
   sSQL = "SELECT Unit_Name,Unit_LongName"
   sSQL = sSQL & " FROM LU_Units"
   sSQL = sSQL & " WHERE Unit_Cat_Id = " & lCategoryID
  
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   If rs.RecordCount = 0 Then
      GoTo exit_sub
'      Err.Raise Number:=(620 + vbObjectError), _
'         Description:="Table tbl_Unit_Conversions or Posc_Conv is empty."
   End If
 
   rs.MoveFirst
   Do While Not rs.EOF
      'mUnits(i - 1) = rs_Units!Unit_Name
      Set li = lvwUOM.ListItems.Add(, , rs.Fields("Unit_Name").Value & "")
      li.ListSubItems.Add , , rs.Fields("Unit_LongName").Value & ""
      
      If li.Text = sAltUOM Then
         Set lvwUOM.SelectedItem = li
      End If
      
      rs.MoveNext
   Loop
 
'   sCategory = cuSI.Category
   lblCategory.Caption = sCategory
   lblDisplayUnit.Caption = sDisplayUOM
   lblAltUnit.Caption = sAltUOM
'
'   'lvwUOM.Clear
'
'   For lVar = LBound(sUnitArr) To UBound(sUnitArr)
'      lvwUOM.ListItems.Add , , sUnitArr(lVar)
'   Next
'
'   'lvwUOM.ListIndex = 0
 
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub
Resume

End Sub


