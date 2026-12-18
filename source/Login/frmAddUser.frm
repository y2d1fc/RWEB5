VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmAddUser 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add User"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8970
   HelpContextID   =   10
   Icon            =   "frmAddUser.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   8970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete User"
      Height          =   375
      Left            =   6600
      TabIndex        =   3
      Top             =   5550
      Width           =   1095
   End
   Begin VB.TextBox txtPassword 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1200
      MaxLength       =   8
      PasswordChar    =   "*"
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   5520
      Visible         =   0   'False
      Width           =   1095
   End
   Begin TrueDBGrid60.TDBGrid tdbgSecurity 
      Height          =   5385
      Left            =   60
      OleObjectBlob   =   "frmAddUser.frx":0442
      TabIndex        =   1
      Top             =   60
      Width           =   8835
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   7800
      TabIndex        =   0
      Top             =   5550
      Width           =   1095
   End
End
Attribute VB_Name = "frmAddUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const abs_start = 1

Public ConnectionString As String
Public ErrorNumber As Long
Public ErrorMsg As String

Private DataChanged As Boolean
Private blnDeletingRow As Boolean
Private MaxRow As Long
Private MaxCol As Integer
Private rs_Security As ADODB.Recordset
Private rs_Clone As ADODB.Recordset
Private rs_LU As ADODB.Recordset
Private cnn As ADODB.Connection

'wyn 06/08/2003
Private mblnAddUser As Boolean
Private mbChangedRow As Boolean
Private mrs_WellSecurity As ADODB.Recordset
Private mrs_ExampleWells As ADODB.Recordset

'wyn 11/08/2003 validation
Private mi_CurrentRow As Variant
Private mblnValidation(3) As Boolean
Private mblnStop As Boolean
Private mi_LastRowRow As Integer
Private mi_currentRowRow As Integer


Private Function DeleteRow(Bookmark As Variant) As Boolean
'DeleteRow is called to logically delete a record
'(row) from the array.  The row to be deleted is
'given by the Bookmark parameter.

    Dim i As Long, Index As Long
    Dim j As Integer
    Dim blnAdminSelected As Boolean

    On Error GoTo err_handler

    'Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
      
    'Check to see if deleting Administrator
    If tdbgSecurity.Columns(1).Value = "ADMIN" Then
        blnAdminSelected = True
    Else
        blnAdminSelected = False
    End If
    
    If Index < abs_start Or Index >= MaxRow + abs_start Or blnAdminSelected Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow = False
        Exit Function
    End If
    
    'Decrement the number of rows in the dataset
    MaxRow = MaxRow - 1
      
    rs_Security.AbsolutePosition = Index
    
    'wyn 06/08/2003
    mrs_WellSecurity.Filter = adFilterNone
    mrs_WellSecurity.Filter = "Sec_User = '" & CStr(rs_Security!Sec_User) & "'"
    If Not (mrs_WellSecurity.EOF And mrs_WellSecurity.BOF) Then
      While Not mrs_WellSecurity.EOF
         mrs_WellSecurity.Delete adAffectCurrent
         mrs_WellSecurity.MoveNext
      Wend
    End If
    mrs_WellSecurity.Filter = adFilterNone
    
    rs_Security.Delete
    
    DeleteRow = True
    DataChanged = True
    
  
    'Calibrate scroll bars based on new dataset size
    tdbgSecurity.ApproxCount = MaxRow
    
exit_function:
    Exit Function
  
err_handler:
   If Not (rs_Security.BOF Or rs_Security.EOF) Then
      LogError Err.Number, Err.Description, Me.Name & ".DeleteRow"
   End If
   Resume exit_function
'Resume
End Function


Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
Dim Index As Long
    
    On Error GoTo err_handler
        
    'Figure out which recordset row the bookmark refers to
    'Index = IndexFromBookmark(Bookmark, abs_Start)
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_start Or Index >= MaxRow + abs_start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        On Error Resume Next
        rs_Security.AbsolutePosition = Index
        If Err.Number <> 0 Then
         GoTo exit_function
        End If
        On Error GoTo err_handler
        Select Case Col
            Case 0, 1: GetUserData = rs_Security![sec_Type]
            Case 2: GetUserData = rs_Security![Sec_UserName]
            Case 3:
            If IsNull(rs_Security.Fields("sec_Password").Value) Then
               GetUserData = ""
            Else
               GetUserData = String$(Len(rs_Security.Fields("sec_Password").Value), "*")
            End If
            Case 4: GetUserData = Format(rs_Security![sec_DateCreated], "dd-Mmm-yyyy")
            Case 5: GetUserData = rs_Security![sec_Remarks]
            Case 6: GetUserData = rs_Security![sec_Password]
            Case Else
                'this should not have happened!
        End Select
        
    End If
    
exit_function:
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".getuserdata"
    Resume exit_function
Resume Next
End Function


Private Function GetNewBookmark() As Variant
'GetNewBookmark is called when we need to create a
'bookmark for a newly added record (row), in tdbgrid.

    Dim NewUserID As String
    Dim ls_WellUserID As String

    On Error GoTo err_handler

    'Since the grid row index of the last record is
    '(MaxRow), the next available index for the row
    'to be added is (MaxRow+1), so create a bookmark for
    'the new row using MaxRow as an index.
    GetNewBookmark = MakeBookmark(MaxRow + abs_start)
    
    'Increment the number of rows in our dataset
    MaxRow = MaxRow + 1
  
    'Add a new row to the dataset
    
    rs_Security.AddNew
    
    On Error Resume Next  'next statement sometimes fires a spurious FieldChangeCompleteError

retry:
    NewUserID = CreateGUID
    rs_Security![Sec_User] = NewUserID
    If Err.Number = -2147217887 Then
        'in FieldChangeCompleteError event adStatus argument is set to
        'adStatusErrorsOcurred, yet pError object is not set!
        'try again with a new guid
        Err.Clear
        GoTo retry
    End If
    
    'wyn 07/08/2003 assign new user to example wells.
    ls_WellUserID = CreateGUID
    If Not (mrs_ExampleWells.EOF And mrs_ExampleWells.BOF) Then
      mrs_ExampleWells.MoveFirst
      While Not mrs_ExampleWells.EOF
         mrs_WellSecurity.AddNew
         mrs_WellSecurity![Well_User_ID] = ls_WellUserID
         mrs_WellSecurity![Sec_User] = NewUserID
         mrs_WellSecurity![Well_ID] = mrs_ExampleWells!Well_ID
         mrs_ExampleWells.MoveNext
      Wend
    End If
    
    mblnAddUser = True
    mi_CurrentRow = GetNewBookmark
    
    On Error GoTo err_handler
    rs_Security![sec_DateCreated] = Now
    
    
    '
    'Calibrate the scroll bars based on the new dataset
    'size.
    tdbgSecurity.ApproxCount = MaxRow
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".GetNewBookmark"

    Resume Next 'exit_function

End Function


Private Function GetRelativeBookmark(Bookmark As Variant, _
        OffSet As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim Index As Long
    
' Compute the row index for the desired row
    Index = IndexFromBookmark(Bookmark, OffSet)

    If Index < abs_start Or Index >= MaxRow + abs_start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(Index)
    End If
End Function



Private Function IndexFromBookmark(Bookmark As Variant, _
        OffSet As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of

' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim Index As Long
    
    If IsNull(Bookmark) Then
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            Index = MaxRow + OffSet + abs_start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            Index = -1 + OffSet + abs_start
        End If
    Else
        ' Convert string to long integer
        Index = Val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If Index >= abs_start And Index < MaxRow + abs_start Then
       IndexFromBookmark = Index
    Else
       IndexFromBookmark = -9999
    End If
End Function



'Private Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
'  Dim Msg As String
'
'
'
'  If Not IsMissing(err_severity) Then
'    Select Case err_severity
'      Case 1
'         Msg = "Please contact Stenning.  A fatal error has occurred.  This application will close." _
'           & Chr(13) & Chr(13) & "Error " & err_no & " from " & module_name & ": " & err_desc
'         MsgBox Msg, vbCritical + vbOKOnly, "Unexpected Error"
'      Case Else
'         Msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
'         MsgBox Msg, vbOKOnly, "Unexpected Error"
'      End Select
'  Else
'    Msg = "Please contact Stenning.  Error " & err_no & " from " & module_name & ": " & err_desc
'    MsgBox Msg, vbOKOnly, "Unexpected Error"
'  End If
'
'
'
'  App.LogEvent Now & ": Error " & err_no & " from " & module_name & ": " & err_desc
'  Exit Sub
'
'End Sub




Private Function MakeBookmark(Index As Long) As Variant

' This support function is used only by the tdbgrid
' support functions. It is not used directly by the
' unbound events. It is a good idea to create a
' MakeBookmark function such that all bookmarks can be
' created in the same way. Thus the method by which
' bookmarks are created is consistent and easy to
' modify. This function creates a bookmark when given
' an array row index.

' Since we have data stored in an array, we will just
' use the array index as our bookmark. We will convert

' it to a string first, using the CStr function.
     
    MakeBookmark = CStr(Index)
End Function




Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim Index As Long
    
    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)
    
    If Index < abs_start Or Index >= MaxRow + abs_start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rs_Security.AbsolutePosition = Index
       If rs_Security.BOF Or rs_Security.EOF Then
         Exit Function
       End If
       
  '    rs_Security.Edit
       DataChanged = True
       Select Case Col
            Case 0
               rs_Security.Fields("sec_Type").Value = Userval
               rs_LU.Filter = "[sec_Type] = '" & Userval & "'"
               rs_Security![sec_Level] = rs_LU![sec_Level]
            Case 1:
            Case 2: rs_Security![Sec_UserName] = Userval
            Case 3: 'rs_Security![sec_Password] = Userval
            Case 4: rs_Security![sec_DateCreated] = Userval
            Case 5: rs_Security![sec_Remarks] = IIf(Len(Userval) = 0, Null, Userval)
            Case 6: rs_Security![sec_Password] = Userval
            Case Else
            ' this should not have happened!
        End Select
        
        StoreUserData = True
               
    End If
    
exit_function:
   Exit Function
    
err_handler:
   If Err.Number <> 3021 Then
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
   End If
    Resume Next 'exit_function
    
End Function


'===========================================================
'Close button
'
'Modified 13/12/05 by Rob Francis
'Description: This now simply closes/hides the form. The previous
'functionality has been removed into separate subroutines.
'===========================================================
Private Sub cmdClose_Click()
    CommitChanges
    Me.Visible = False
End Sub


'===========================================================
'Delete button
'
'Created: 13/12/05 by Rob Francis
'Description: This will first check to see that there is a valid
'selected item in the TrueDBGrid control. It will then prompt
'the user for confirmation before calling the same function
'as used by the TrueDBGrid control for deleting.
'===========================================================
Private Sub cmdDelete_Click()
    'first check for a valid selected row
    If tdbgSecurity.SelBookmarks.Count = 1 Then
        If ConfirmDelete Then
            'set the boolean indicating that we are trying to delete
            blnDeletingRow = True
            
            'delete the selected row
            DeleteRow tdbgSecurity.SelBookmarks.Item(0)
            
            'commit and save our changes
            SaveAndRefreshGrid
            
            'clear the boolean as we have completed our delete
            blnDeletingRow = False
        End If
    Else
        'no row selected so give user feedback
        Dim strMessage As String
        strMessage = "Please select an entire row first."
        MsgBox strMessage, vbInformation, "Could not delete row"
    End If
End Sub


'===========================================================
'CommitChanges
'===========================================================
Private Sub CommitChanges()
Dim li_Count As Integer
Dim li_Index As Integer
Dim lblnRowDirty As Boolean
Dim lblnValidation As Boolean

Dim ls_Seclabel As String
Dim ls_Username As String
Dim ls_Password As String

    
   
   lblnRowDirty = False
   li_Count = tdbgSecurity.Columns.Count
   For li_Index = 0 To li_Count - 1
      If Len(tdbgSecurity.Columns(li_Index).Text) <> 0 Then
         lblnRowDirty = True
      End If
   Next
         
   lblnValidation = True
   'if we are not deleting a row then validate required fields first
   If blnDeletingRow = False Then
        If Len(Trim(tdbgSecurity.Columns(0).Value)) = 0 Then
           If lblnRowDirty = True Then
              MsgBox "Please select a Security Type.", vbOKOnly, "Input Error"
              lblnValidation = False
           End If
        ElseIf Len(Trim(tdbgSecurity.Columns(2).Value)) = 0 Then
           If lblnRowDirty = True Then
              MsgBox "Please enter a username", vbOKOnly, "Input Error"
              lblnValidation = False
           End If
'        ElseIf Len(Trim(tdbgSecurity.Columns(3).Value)) = 0 Then
'           If lblnRowDirty = True Then
'              MsgBox "Please enter a password.", vbOKOnly, "Input Error (2)"
'              lblnValidation = False
'           End If
        End If
   End If
   
   If lblnValidation = True Then AddDeleteReferences
End Sub


'===========================================================
'AddDeleteReferences
'===========================================================
Private Sub AddDeleteReferences()

     If DataChanged Then
         On Error Resume Next
         tdbgSecurity.Update
     End If
   
     If DataChanged Then
       cnn.Open
       
       'wyn 06/08/2003 add/delete references from Well_User_Sec table
       If mblnAddUser = True Then
         Set rs_Security.ActiveConnection = cnn
         rs_Security.UpdateBatch
         Set rs_Security.ActiveConnection = Nothing
         
         Set mrs_WellSecurity.ActiveConnection = cnn
         mrs_WellSecurity.UpdateBatch
         Set mrs_WellSecurity.ActiveConnection = Nothing
       Else
         Set mrs_WellSecurity.ActiveConnection = cnn
         mrs_WellSecurity.UpdateBatch
         Set mrs_WellSecurity.ActiveConnection = Nothing
         
         Set rs_Security.ActiveConnection = cnn
         rs_Security.UpdateBatch
         Set rs_Security.ActiveConnection = Nothing
       End If
       
       
       cnn.Close
       rs_Security.Close
       mrs_WellSecurity.Close
       Set rs_Security = Nothing
       Set mrs_WellSecurity = Nothing
       Set cnn = Nothing
     End If
     
End Sub



Public Sub Initialise()
  
  Dim sSQL As String
  Dim cItem As TrueDBGrid60.ValueItem
  
  On Error GoTo err_handler
  
  Set cnn = New ADODB.Connection
  cnn.ConnectionString = ConnectionString
  cnn.Open
  Set rs_Security = New ADODB.Recordset
  rs_Security.CursorLocation = adUseClient
    
  sSQL = "SELECT sec_User, sec_Type, sec_Level, sec_UserName, sec_Password, " _
    & "sec_DateCreated, sec_Remarks From tblSecurity_User ORDER BY sec_DateCreated" 'ORDER BY sec_UserName
    
  rs_Security.Open sSQL, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
  Set rs_Security.ActiveConnection = Nothing
  cnn.Close
 
  rs_Security.Properties("Update Criteria") = adCriteriaKey
  Set rs_Clone = New ADODB.Recordset
  Set rs_Clone = rs_Security
 
 
' set up grid
  Set rs_LU = New ADODB.Recordset
  rs_LU.CursorLocation = adUseClient
  sSQL = "SELECT sec_Type, sec_Level, sec_Label From LU_Sec_UserType ORDER BY sec_Label"
  cnn.Open
  rs_LU.Open sSQL, cnn, adOpenForwardOnly, adLockReadOnly, adCmdText
  Set rs_LU.ActiveConnection = Nothing
  cnn.Close
  
  tdbgSecurity.Columns(0).ValueItems.Clear
  tdbgSecurity.Columns(1).ValueItems.Clear
  tdbgSecurity.Columns(0).ValueItems.Translate = True
  tdbgSecurity.Columns(1).ValueItems.Translate = True
  tdbgSecurity.Columns(0).ValueItems.Presentation = dbgComboBox
  
  Set cItem = New TrueDBGrid60.ValueItem
  
  Do While Not rs_LU.EOF
    cItem.Value = rs_LU!sec_Type
    cItem.DisplayValue = rs_LU!sec_label
    tdbgSecurity.Columns(0).ValueItems.Add cItem
    cItem.Value = rs_LU!sec_Type
    cItem.DisplayValue = rs_LU!sec_Level
    tdbgSecurity.Columns(1).ValueItems.Add cItem
    rs_LU.MoveNext
  Loop
  
  MaxCol = 7
  MaxRow = rs_Security.RecordCount
  tdbgSecurity.ReBind
  If MaxRow > 0 Then
    rs_Security.MoveLast
    tdbgSecurity.Bookmark = MakeBookmark(rs_Security.AbsolutePosition)
  End If
 
  DataChanged = False
  ErrorMsg = ""
  ErrorNumber = 0
 
  'wyn 06/08/2003
  mblnAddUser = False
  db_Load_WellSecurity
  db_Load_ExampleWell
  
exit_sub:
  Exit Sub
  
err_handler:
  ErrorNumber = Err.Number
  ErrorMsg = Err.Description
  Err.Clear
  GoTo exit_sub
  
End Sub



Private Sub Form_Load()
'   tdbgSecurity.Columns(3).ExternalEditor = txtPassword
   txtPassword.BorderStyle = 0
   txtPassword.PasswordChar = "*"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Dim lresp As Long
' If the Close button was pressed, hide the
   '   dialog box instead of unloading it.
   If UnloadMode = vbFormControlMenu Then
      If DataChanged Then
        lresp = MsgBox("Save Changes?", vbYesNo)
        If lresp = vbYes Then
          cnn.Open
          Set rs_Security.ActiveConnection = cnn
          rs_Security.UpdateBatch
          Set rs_Security.ActiveConnection = Nothing
          cnn.Close
        End If
      End If
      Cancel = True
      Me.Visible = False
   End If
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  rs_Security.Close
  Set rs_Security = Nothing
  rs_LU.Close
  Set rs_LU = Nothing
  Set cnn = Nothing
End Sub


Private Sub tdbgSecurity_AfterColEdit(ByVal ColIndex As Integer)
      'check the username
      mblnValidation(1) = False
      If Len(Trim(tdbgSecurity.Columns(2).Value)) = 0 Then
         mblnValidation(1) = True
      End If
      
'      'check the password
'      mblnValidation(2) = False
'      If Len(Trim(tdbgSecurity.Columns(3).Value)) = 0 Then
'         mblnValidation(2) = True
'      End If
End Sub


Private Sub ShowPasswordEditor()
   With txtPassword
      .Left = tdbgSecurity.Splits(0).Columns(3).Left + tdbgSecurity.Left + (Screen.TwipsPerPixelX * 2) '+ 90
      .Top = tdbgSecurity.RowTop(tdbgSecurity.Row) + tdbgSecurity.Top + (Screen.TwipsPerPixelY * 2) '+ 400 - (Screen.TwipsPerPixelY * 2)
      .Width = tdbgSecurity.Splits(0).Columns(3).Width - Screen.TwipsPerPixelX '+ 40
      .Height = tdbgSecurity.RowHeight - Screen.TwipsPerPixelY
      .Text = tdbgSecurity.Splits(0).Columns(6).Value
      
      .Visible = True
      .TabIndex = tdbgSecurity.TabIndex '- 1
      tdbgSecurity.TabStop = False
      .SetFocus
   End With
End Sub


'===========================================================
'tdbgSecurity_AfterDelete
'
'Created: 14/12/05 by Rob Francis
'Description: This will simply commit the changes and refresh
'the data grid after each delete. Note: only deletes made
'within the TrueDBGrid control will cause this event to fire.
'===========================================================
Private Sub tdbgSecurity_AfterDelete()
    SaveAndRefreshGrid
End Sub


'===========================================================
'tdbgSecurity_AfterInsert
'
'Created: 14/12/05 by Rob Francis
'Description: This will simply commit the changes and refresh
'the data grid after each insert. Note: only inserts made
'within the TrueDBGrid control will cause this event to fire.
'===========================================================
Private Sub tdbgSecurity_AfterInsert()
'    SaveAndRefreshGrid
End Sub


'===========================================================
'SaveAndRefreshGrid
'
'Created: 14/12/05 by Rob Francis
'Description: This will simply commit the changes and refresh
'the data grid after each insert.
'===========================================================
Private Sub SaveAndRefreshGrid()
    'actually commit the changes
    CommitChanges
    
    'refresh the TrueDBGrid from the data source
    Initialise
End Sub


Private Sub tdbgSecurity_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
   If ColIndex = 3 Then
      ShowPasswordEditor
    'If Not dbgPressures.Splits(0).Locked Then
'      txtPassword.Left = tdbgSecurity.Splits(0).Columns(ColIndex).Left + (Screen.TwipsPerPixelX * 2) '+ 90
'      txtPassword.Top = tdbgSecurity.RowTop(tdbgSecurity.Row) + (Screen.TwipsPerPixelY * 2) '+ 400 - (Screen.TwipsPerPixelY * 2)
'      txtPassword.Width = tdbgSecurity.Splits(0).Columns(ColIndex).Width - Screen.TwipsPerPixelX '+ 40
'      txtPassword.Height = tdbgSecurity.RowHeight - Screen.TwipsPerPixelY
'      txtPassword.Text = tdbgSecurity.Splits(0).Columns(6).Value
'
'      txtPassword.Visible = True
'      txtPassword.TabIndex = tdbgSecurity.TabIndex - 1
'      txtPassword.SetFocus
'      txtPassword.BorderStyle = 0
'      txtPassword.PasswordChar = ""
   'End If
      Cancel = True
   End If
End Sub

Private Sub tdbgSecurity_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)

'wyn 13/08/2003 - validating Sec Type
Dim ls_Seclabel As String
Dim ls_Username As String
Dim ls_Password As String

    If Len(Trim(tdbgSecurity.Columns(ColIndex))) = 0 And ColIndex <> 0 Then
        Exit Sub
    End If

    ls_Seclabel = UCase(tdbgSecurity.Columns(0).Text)
    ls_Username = UCase(tdbgSecurity.Columns(2).Text)
    ls_Password = tdbgSecurity.Columns(3).Text

    Select Case ColIndex
        Case 0

            'wyn 13/08/2003 - validating Sec Type
            rs_Clone.Filter = adFilterNone
            rs_LU.Filter = adFilterNone
            rs_LU.Filter = "Sec_Label = '" & ls_Seclabel & "'"
            If Not (rs_LU.EOF And rs_LU.BOF) Then
               If tdbgSecurity.Columns(0).Value = "ADMIN" Then
               ' test there are no other admin users
                 rs_Clone.Filter = "[sec_Type] = 'ADMIN'"
                 If rs_Clone.RecordCount > 0 Then
                   If rs_Clone.AbsolutePosition <> Val(tdbgSecurity.GetBookmark(0)) Then
                     MsgBox "You can only have one Administrator."
                     Cancel = True
                   End If
                 End If
               ElseIf tdbgSecurity.Columns(0).Value = "OPS" Then
                    'test there are no other Ops Geologists
                    rs_Clone.Filter = "[sec_Type] = 'OPS'"
                    If rs_Clone.RecordCount >= 3 Then   'Zero based index on the recordset
                       'Don't allow new ops geo to be added.
                       If rs_Clone.AbsolutePosition <> Val(tdbgSecurity.GetBookmark(0)) Then
                           MsgBox "You can only have three Ops Geologist Accounts."
                           Cancel = True
                       End If
                    End If
               Else
                 tdbgSecurity.Columns(1).Value = tdbgSecurity.Columns(0).Value
               End If
            End If
            rs_LU.Filter = adFilterNone
            rs_Clone.Filter = adFilterNone
        Case 2
            rs_Clone.Filter = adFilterNone
            rs_Clone.Filter = "[sec_UserName] = '" & ls_Username & "'"
            If rs_Clone.RecordCount > 0 Then
              'If rs_Clone.AbsolutePosition <> Val(tdbgSecurity.GetBookmark(0)) Then
                MsgBox "Please enter a unique username."
                Cancel = True
              'End If
            End If
            rs_Clone.Filter = adFilterNone
        Case 3
            'checking that the password field is not empty
            If ls_Password = "" Then
                MsgBox "Please enter a password. You cannot use nothing."
                Cancel = True
            End If
        Case Else
    End Select

End Sub

Private Sub tdbgSecurity_BeforeDelete(Cancel As Integer)
    If ConfirmDelete = False Then Cancel = -1
End Sub


'==============================================================================
'ConfirmDelete
'==============================================================================
Private Function ConfirmDelete() As Boolean
Dim sMsg As String
    'Check to see if deleting Administrator
    If tdbgSecurity.Columns(1).Value = "ADMIN" Then
        sMsg = "You cannot delete the Administrator account."
        MsgBox sMsg, vbInformation, "Delete Denied"
        ConfirmDelete = False
    Else
        'it is not an administrator account so ask user
        sMsg = "Delete User " & Trim$(tdbgSecurity.Columns(2)) & "?"
        If MsgBox(sMsg, vbQuestion + vbOKCancel, "Confirm Delete?") = vbCancel Then
            ConfirmDelete = False
        Else
            ConfirmDelete = True
        End If
    End If
End Function


Private Sub tdbgSecurity_BeforeRowColChange(Cancel As Integer)
'==============================================================================
'Description: Validates Security Type and Username fields.
'
'Date             Programmer     Comments
'08/08/2003       Wei Nang       Initial Creation
'==============================================================================

Dim lblnRowDirty As Boolean
Dim li_Count As Integer
Dim li_Index As Integer

   
   mi_LastRowRow = tdbgSecurity.Row
      
   lblnRowDirty = False
   li_Count = tdbgSecurity.Columns.Count
   For li_Index = 0 To li_Count - 1
      If Len(tdbgSecurity.Columns(li_Index).Text) <> 0 Then
         lblnRowDirty = True
         mblnStop = False
      End If
   Next
   'wyn 07/08/2003 validate mandatory fields.
   If mblnStop = False Then
      mblnValidation(0) = False
      mblnValidation(1) = False
      mblnValidation(2) = False
      If Len(Trim(tdbgSecurity.Columns(0).Value)) = 0 Then
         If lblnRowDirty = True Then
            mblnValidation(0) = True
         End If
      ElseIf Len(Trim(tdbgSecurity.Columns(2).Value)) = 0 Then
         If lblnRowDirty = True Then
            mblnValidation(1) = True
         End If
'      ElseIf Len(Trim(tdbgSecurity.Columns(3).Value)) = 0 Then
'         If lblnRowDirty = True Then
'            mblnValidation(2) = True
'         End If
      End If
   Else
      If Len(Trim(tdbgSecurity.Columns(0).Value)) = 0 Then
         mblnValidation(0) = True
         mblnStop = False
      ElseIf Len(Trim(tdbgSecurity.Columns(2).Value)) = 0 Then
         mblnValidation(1) = True
         mblnStop = False
'      ElseIf Len(Trim(tdbgSecurity.Columns(3).Value)) = 0 Then
'         mblnValidation(2) = True
'         mblnStop = False
      Else
         mblnStop = True
      End If
      
   End If
   
End Sub

Private Sub tdbgSecurity_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
   txtPassword.Visible = False
End Sub

Private Sub tdbgSecurity_Error(ByVal DataError As Integer, Response As Integer)
    Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgSecurity.ErrorText, Me.Name & ".tdbgSecurity_Error (TrueDBGrid)"
        Response = 0
    End If
End Sub

Private Sub tdbgSecurity_GotFocus()
   DoEvents
   
   If tdbgSecurity.Col = 3 Then
      ShowPasswordEditor
   End If
End Sub

Private Sub tdbgSecurity_KeyPress(KeyAscii As Integer)
   If KeyAscii = 17 Then 'Control
       tdbgSecurity.EditActive = True
   End If
End Sub

Private Sub tdbgSecurity_LostFocus()
  On Error Resume Next
  If tdbgSecurity.DataChanged Then
      tdbgSecurity.Update
  End If
End Sub



Private Sub tdbgSecurity_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'==============================================================================
'Description: Validates Security Type and Username fields.
'
'Date             Programmer     Comments
'08/08/2003       Wei Nang       Initial Creation
'==============================================================================

   txtPassword.Visible = False
   
   mi_currentRowRow = tdbgSecurity.Row
   
   If mblnValidation(0) = True Or mblnValidation(1) = True Or mblnValidation(2) = True Then
      'goto last row and error column
      If mblnStop = False Then
         If LastRow <> tdbgSecurity.Bookmark Then
            tdbgSecurity.Bookmark = mi_CurrentRow
            mblnStop = True
            
            If mblnValidation(0) = True Then
               MsgBox "Please select a Security Type.", vbOKOnly, "Input Error"
            ElseIf mblnValidation(1) = True Then
               MsgBox "Please enter a username.", vbOKOnly, "Input Error"
'            ElseIf mblnValidation(2) = True Then
'               MsgBox "Please enter a password.", vbOKOnly, "Input Error (1)"
            End If
         Else
            mblnStop = False
            If mi_currentRowRow <> mi_LastRowRow Then
               If mi_CurrentRow <> 0 Then
                  tdbgSecurity.Bookmark = mi_CurrentRow
                  mblnStop = True
               End If
            End If
         End If
      End If
   Else
    
      If tdbgSecurity.Col = 3 Then
         ShowPasswordEditor
      End If
   End If

   mi_CurrentRow = tdbgSecurity.Bookmark

End Sub

Private Sub tdbgSecurity_RowResize(Cancel As Integer)
   txtPassword.Visible = False
End Sub

Private Sub tdbgSecurity_Scroll(Cancel As Integer)
   txtPassword.Visible = False
End Sub

Private Sub tdbgSecurity_SelChange(Cancel As Integer)
  tdbgSecurity.SetFocus
End Sub

Private Sub tdbgSecurity_UnboundAddData(ByVal RowBuf As TrueDBGrid60.RowBuffer, NewRowBookmark As Variant)
    Dim i As Integer, non_null As Integer, icount As Integer
    Dim NewVal As Variant
    
    On Error GoTo err_handler
    
'   Create a new row in the array and get a bookmark for
'   the new row
    NewRowBookmark = GetNewBookmark()

    

   'Loop over all the columns of the row, storing non-Null values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        'Note that since only one row of data may be
        'added at a time, the first index of the row
        'buffer Value array is always 0.
        NewVal = RowBuf.Value(0, i)
        If IsNull(NewVal) Then
            'The row buffer does not contain a value for
            'this column.  A default value should be set.
            'A convenient value is the default value for
            'the column.
            NewVal = tdbgSecurity.Columns(i).DefaultValue
        Else
            'Now store the new values.
            If Not StoreUserData(NewRowBookmark, i, NewVal) Then
                'Storage of the data has failed.  Delete the
                'added row using a function, DeleteRow, which
                'takes a bookmark as an argument.  Also,
                'indicate that the update has failed by setting
                'RowCount to 0.
                DeleteRow NewRowBookmark
                RowBuf.RowCount = 0
                Exit Sub             'It failed, so exit the event.
            Else
                icount = icount + 1  'count successful column changes
            End If
        End If
    Next i
  
    If icount > 0 Then
        rs_Security.Update
        DataChanged = True
    End If
   
   
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundAddData"
    Resume exit_sub
End Sub

Private Sub tdbgSecurity_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub tdbgSecurity_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid60.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
Dim ColIndex As Integer, j As Integer
Dim RowsFetched As Integer, i As Long
Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler
    
    RowsFetched = 0
      
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = GetUserData(Bookmark, ColIndex)
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
    ' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
    ' Set the approximate scroll bar position. Only
    ' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
        ApproximatePosition = NewPosition
    tdbgSecurity.ApproxCount = MaxRow
     
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundReadDataEx"
    Resume exit_sub
  
End Sub

Private Sub tdbgSecurity_UnboundWriteData(ByVal RowBuf As TrueDBGrid60.RowBuffer, WriteLocation As Variant)
    Dim i As Integer, icount As Integer
  
    On Error GoTo err_handler
    
    'Loop over all the columns of the row, storing
    'all values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, RowBuf.Value(0, i)) Then
                RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i
    
    If icount > 0 Then
        rs_Security.Update
        DataChanged = True
    End If
    
exit_sub:
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgSecurity_UnboundWriteData"
    Resume exit_sub
End Sub

Private Sub db_Load_WellSecurity()
'==============================================================================
'Description: Load Well Security information
'
'Date             Programmer     Comments
'04/08/2003       Wei Nang       Initial Creation
'==============================================================================

Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSQL = "select Well_User_ID, Well_ID, Sec_User " _
         & "from Well_User_Sec "

   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   rs_Recordset.Open sSQL, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set mrs_WellSecurity = rs_Recordset.Clone
   
exit_sub:
    Set rs_Recordset = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_WellSecurity"
    Resume exit_sub

End Sub

Private Sub db_Load_ExampleWell()
'==============================================================================
'Description: To Assign new users to any example wells.
'
'Date             Programmer     Comments
'04/08/2003       Wei Nang       Initial Creation
'==============================================================================

Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSQL = "Select seq as Well_ID, Well " _
        & "From Well_Table " _
        & "Where well like '%example%'"
   
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.Open sSQL, cnn, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnn, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set mrs_ExampleWells = rs_Recordset.Clone
  
exit_sub:
    Set rs_Recordset = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_ExampleWell"
    Resume exit_sub

End Sub

Private Sub RWEB_Close()
    If cnn.State <> adStateClosed Then
        cnn.Close
    End If
End Sub


Private Sub RWEB_Open()
    If cnn.State <> adStateOpen Then
        cnn.Open
    End If
End Sub


' ##SUMMARY Password is changed by the user.
' ##RETURNS Nothing
' ##REMARKS Whenever the user changes the password which is stored in a separate textbox
' ##REMARKS although visibly displayed in the TrueDBGrid, the password must first be encrypted
' ##REMARKS as it will go into the database when the recordset is updated/committed.
Private Sub txtPassword_Change()
Dim objEncrypt As New clsEncryption
    ' ## Assign the encrypted password to the TrueDBGrid.
    tdbgSecurity.Splits(0).Columns(6).Value = objEncrypt.EncryptDecryptSameSize(txtPassword.Text)
End Sub

Private Sub txtPassword_GotFocus()
   txtPassword.SelStart = 0
   txtPassword.SelLength = Len(txtPassword.Text)
   
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
   
'   If Shift And vbShiftMask = vbShiftMask Then
'      bShiftPressed = True
'   Else
'      bShiftPressed = False
'   End If
   
   Select Case KeyCode
      Case vbKeyUp
         tdbgSecurity.SetFocus
         SendKeys "{UP}"
      Case vbKeyDown
         tdbgSecurity.SetFocus
         SendKeys "{DOWN}"
      Case vbKeyLeft
         If txtPassword.SelStart = 0 Then
            tdbgSecurity.SetFocus
            SendKeys "{LEFT}"
         End If
      Case vbKeyRight
         If (txtPassword.SelStart + txtPassword.SelLength) = Len(txtPassword.Text) Then
            tdbgSecurity.SetFocus
            SendKeys "{RIGHT}"
         End If
      
      Case vbKeyHome
         tdbgSecurity.SetFocus
         SendKeys "{HOME}"
      Case vbKeyEnd
         tdbgSecurity.SetFocus
         SendKeys "{END}"
      Case vbKeyPageDown
         tdbgSecurity.SetFocus
         SendKeys "{PGDN}"
      Case vbKeyPageUp
         tdbgSecurity.SetFocus
         SendKeys "{PGUP}"
      Case vbKeyTab
'         tdbgSecurity.SetFocus
'         SendKeys "{TAB}"
      
   End Select
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
'   If KeyAscii = vbKeyTab Then
'      tdbgSecurity.SetFocus
'      SendKeys "{TAB}"
'   End If
   'KeyAscii = vbKeyBack
End Sub

Private Sub txtPassword_KeyUp(KeyCode As Integer, Shift As Integer)
'   If KeyCode = vbKeyTab Then
'      tdbgSecurity.SetFocus
'      SendKeys "{TAB}"
'   End If

End Sub

Private Sub txtPassword_LostFocus()
    txtPassword.Visible = False
    DoEvents
    tdbgSecurity.TabIndex = txtPassword.TabIndex
    tdbgSecurity.TabStop = True
End Sub
