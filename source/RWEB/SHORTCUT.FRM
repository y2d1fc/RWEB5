VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmAbbreviations 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Abbreviations List"
   ClientHeight    =   6990
   ClientLeft      =   2340
   ClientTop       =   1380
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6990
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Auto Text Records"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   240
      TabIndex        =   7
      Top             =   1560
      Width           =   5295
      Begin TrueDBGrid80.TDBGrid dbgAbbreviations 
         Height          =   4455
         Left            =   120
         OleObjectBlob   =   "SHORTCUT.frx":0000
         TabIndex        =   8
         Top             =   240
         Width           =   5055
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Search"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      TabIndex        =   6
      Top             =   720
      Width           =   5295
      Begin VB.PictureBox Frame2Pic 
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   4080
         ScaleHeight     =   435
         ScaleWidth      =   1155
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   240
         Width           =   1155
         Begin VB.CommandButton btnSearch 
            Caption         =   "Search"
            Height          =   375
            Left            =   0
            TabIndex        =   13
            Top             =   0
            Width           =   1095
         End
      End
      Begin VB.TextBox txtSearch 
         Height          =   375
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   3375
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sort and Search Order"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   5
      Top             =   0
      Width           =   5295
      Begin VB.PictureBox Frame1Pic 
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   1320
         ScaleHeight     =   315
         ScaleWidth      =   3165
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   240
         Width           =   3165
         Begin VB.OptionButton optShortCut 
            Caption         =   "Shortcut"
            Height          =   255
            Left            =   0
            TabIndex        =   11
            Top             =   0
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optExpansion 
            Caption         =   "Expansion"
            Height          =   255
            Left            =   1920
            TabIndex        =   10
            Top             =   0
            Width           =   1095
         End
      End
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&OK"
      Height          =   375
      Left            =   4440
      TabIndex        =   3
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton btnAbbrEdit 
      Caption         =   "&Edit"
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton btnAddNew 
      Caption         =   "&Add New..."
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   6480
      Width           =   1095
   End
End
Attribute VB_Name = "frmAbbreviations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 9
Option Explicit

Private bSortBy As Boolean
Private XAbbreviations As XArrayDB
Private ThisModule As String


Private Sub Initialise()
  
  
' Dim db As dao.Database
  
  Dim i As Long, j As Integer
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".Initialise"
  
  frmCurLitho.rsFound.Sort = IIf(bSortBy, "Shortcut", "Expansion") & " ASC"

  
  XAbbreviations.ReDim 1, frmCurLitho.rsFound.RecordCount, 0, 2

  If frmCurLitho.rsFound.RecordCount > 0 Then
    frmCurLitho.rsFound.MoveFirst
  
    i = 0
    Do While Not frmCurLitho.rsFound.EOF
      i = i + 1
      For j = 0 To 2
        XAbbreviations(i, j) = Trim(frmCurLitho.rsFound.Fields(j).Value)
      Next j
      frmCurLitho.rsFound.MoveNext
    Loop
    frmCurLitho.rsFound.MoveFirst
  End If

' Bind True DBGrid Control to this XArrayDB instance


  Set dbgAbbreviations.Array = XAbbreviations
  dbgAbbreviations.Refresh
  
' enable edit buttons appropriately
  btnDelete.Enabled = XAbbreviations.UpperBound(1) > 0
  btnAbbrEdit.Enabled = XAbbreviations.UpperBound(1) > 0
  
'  rs_Abbreviations.Close
'  Set rs_Abbreviations = Nothing
'  db.Close
'  Set db = Nothing
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
End Sub


Private Sub btnAddNew_Click()

    'Procedure created by PB on the 17/6/97
    'It was last modified on the 17/6/97
    'This procedure allows the user to add a new abbreviation to the AutoText table.
    
    
    Dim lNewSeq As Long
'   Dim rsDummy As dao.Recordset
'   Dim dbDummy As dao.Database
'   Dim sSQL As String


    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnAddNew_Click"
    
    ShowStatus ("Adding new abbreviation...")
    
    If frmCurLitho.rsFound.RecordCount > 0 Then
      frmCurLitho.rsFound.Sort = "SCID ASC"
      frmCurLitho.rsFound.MoveLast
      lNewSeq = frmCurLitho.rsFound!SCID + 1
    Else
      lNewSeq = 1
    End If
   
  ' Let the edit screen edit this abbreviation
    Load frmAbbrAE
    frmAbbrAE.InitialiseAdd
    ShowStatus ("")
    frmAbbrAE.Show vbModal
    
  ' if OK, save the new abbreviation
    If frmAbbrAE.Retval = ok Then
    
      frmCurLitho.rsFound.AddNew
      frmCurLitho.rsFound![SCID] = lNewSeq
      If frmAbbrAE.txtShortcut.DataChanged Then
        frmCurLitho.rsFound![Shortcut] = Trim(frmAbbrAE.txtShortcut)
      End If
      If frmAbbrAE.txtExpansion.DataChanged Then
        frmCurLitho.rsFound![Expansion] = Trim(frmAbbrAE.txtExpansion.Text)
      End If
     
      frmCurLitho.rsFound.Update
      
   '  reset grid
      Initialise
      
    End If
     
    Unload frmAbbrAE
   
     
exit_sub:
  Exit Sub
    
err_handler:
  If Err.Number = -2147217887 Then
    Err.Clear
    Resume Next
  End If
  LogError Err.Number, Err.Description, ThisModule
  Resume Next 'exit_sub
          

End Sub

Private Sub btnAbbrEdit_Click()
    
'    Dim dummy As Integer
'    Dim sMsg As String
     Dim sBM As Variant
'    Dim db As dao.Database
'    Dim sSQL As String
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnAbbrEdit_Click"


    Load frmAbbrAE
    SendAbbrInfo ' Pass record values to edit form
    frmAbbrAE.InitialiseEdit
    sBM = dbgAbbreviations.Bookmark
    frmAbbrAE.Show vbModal
     
    If frmAbbrAE.Retval = ok Then
    ' The return values have been validated, update the database
    ' sSQL = "Update ShortCut_Table Set " _
    '    & "[Shortcut] = " & sqlchar(frmAbbrAE.sShortcut) & ", " _
    '    & "[Expansion] = " & sqlchar(frmAbbrAE.sExpansion) _
    '    & "Where [ID] = " & dbgAbbreviations.Columns(0)
    '
    ' Set db = OpenDatabase(sDBAutoText)
    ' DBEngine.BeginTrans
    ' db.Execute sSQL, dbFailOnError
    ' DBEngine.CommitTrans
    ' db.Close
    ' Set db = Nothing
            
      frmCurLitho.rsFound.MoveFirst
      frmCurLitho.rsFound.Find "[SCID] = " & dbgAbbreviations.Columns(0)
      If Not frmCurLitho.rsFound.EOF Then
        With frmAbbrAE
            If .txtShortcut.DataChanged Then
                frmCurLitho.rsFound![Shortcut] = frmAbbrAE.sShortcut
            End If
            If .txtExpansion.DataChanged Then
                frmCurLitho.rsFound![Expansion] = frmAbbrAE.sExpansion
            End If
            frmCurLitho.rsFound.Update
            End With
      End If
      
      Initialise
      dbgAbbreviations.Bookmark = sBM
                
      Unload frmAbbrAE
        
    End If

exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    


End Sub


Private Sub btnDelete_Click()


 '  Dim db As dao.Database
 '  Dim sSQL As String
    
    On Error GoTo err_handler
    ThisModule = Me.Name & ".btnDelete_Click"


    If (MsgBox("Delete this Abbreviation?", vbYesNo + vbQuestion, "Abbreviation Delete") = vbYes) Then
     
    '  sSQL = "Delete From ShortCut_Table where [ID] = " _
    '    & dbgAbbreviations.Columns(0)
    '
    '  Set db = OpenDatabase(sDBAutoText)
    '
    '  DBEngine.BeginTrans
    '  db.Execute sSQL, dbFailOnError
    '  DBEngine.CommitTrans
    
      frmCurLitho.rsFound.MoveFirst
      frmCurLitho.rsFound.Find "[SCID] = " & dbgAbbreviations.Columns(0)
      If Not frmCurLitho.rsFound.EOF Then
        frmCurLitho.rsFound.Delete
      End If
    
      
      Initialise
     
    End If

    

    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    

End Sub

Private Sub btnSearch_Click()


  Dim i As Integer, row As Long
  Dim bm As Variant
  
  On Error GoTo err_handler
  ThisModule = Me.Name & ".btnSearch_Click"

  If Len(txtSearch.Text) > 0 Then
    row = XAbbreviations.Find(1, IIf(optExpansion, 2, 1), Trim(txtSearch), XORDER_ASCEND, XCOMP_GE, XTYPE_STRING)
    If row = 0 Then
      i = MsgBox("No Match Found For " & txtSearch & ".", vbExclamation + vbOKOnly, "No Match")
    Else
      Do While dbgAbbreviations.SelBookmarks.Count > 0
        dbgAbbreviations.SelBookmarks.Remove 0
      Loop
      dbgAbbreviations.SelBookmarks.Add row
      dbgAbbreviations.Bookmark = row
    End If
  End If

    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
End Sub

Private Sub Command3_Click()
  Unload Me
End Sub


Private Sub SendAbbrInfo()
On Error Resume Next
    ' Send the current Abbreviation information to the Add/Edit screen
    
    frmAbbrAE.sShortcut = Trim(dbgAbbreviations.Columns(1))
    frmAbbrAE.sExpansion = Trim(dbgAbbreviations.Columns(2))

End Sub


Private Sub Form_Load()
Dim i As Integer
' Dim db As dao.Database
    
   On Error GoTo err_handler
   ThisModule = Me.Name & ".Form_Load"
     
   FontFormControls Me
  
' Datasource Initialisation
' Set db = OpenDatabase(sDBAutoText)
        
'  Set rs_Abbreviation = New ADODB.Recordset
'  Set rs_Abbreviation = frmCurLitho.rsFound
  
  
  bSortBy = True
       
  txtSearch.Text = ""
  btnSearch.Enabled = False

  Set XAbbreviations = New XArrayDB  'will populate grid
    
  Initialise  'populate grid
    
    btnAddNew.Enabled = bWriteOK
    btnAbbrEdit.Enabled = bWriteOK
    btnDelete.Enabled = bWriteOK
    
  'xCentre Me
    
exit_sub:
   LockFormControls Me
   optShortCut.Enabled = True
   optExpansion.Enabled = True
   txtSearch.Locked = False
   txtSearch.Enabled = True
   txtSearch.BackColor = vbWindowBackground
   btnSearch.Enabled = True
   
   Command3.Enabled = True
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub
    
End Sub


Private Sub Form_Unload(Cancel As Integer)

   'Store any changes pending
   RWEB_Open
   Set frmCurLitho.rsFound.ActiveConnection = cnRweb
   frmCurLitho.rsFound.UpdateBatch
   Set frmCurLitho.rsFound.ActiveConnection = Nothing
   RWEB_Close
End Sub


Private Sub optExpansion_Click()
   On Error GoTo err_handler
   ThisModule = Me.Name & ".optExpansion_Click"

'  Sort the grid on Expansion column

   bSortBy = False

   XAbbreviations.QuickSort XAbbreviations.LowerBound(1), XAbbreviations.UpperBound(1), _
     2, XORDER_ASCEND, XTYPE_STRING
   dbgAbbreviations.Refresh
    
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
End Sub

Private Sub optShortCut_Click()
   On Error GoTo err_handler
   ThisModule = Me.Name & ".optShortCut_Click"
   
   'Sort the grid on Shortcut column
   
    bSortBy = True
    
    XAbbreviations.QuickSort XAbbreviations.LowerBound(1), XAbbreviations.UpperBound(1), _
      1, XORDER_ASCEND, XTYPE_STRING
    dbgAbbreviations.Refresh
    
exit_sub:
  Exit Sub
    
err_handler:
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
        
End Sub




Private Sub txtSearch_Change()

If txtSearch.Text = "" Then
    btnSearch.Enabled = False
Else
    btnSearch.Enabled = True
End If

End Sub


Private Sub txtSearch_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
