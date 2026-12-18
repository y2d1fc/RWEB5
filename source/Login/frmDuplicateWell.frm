VERSION 5.00
Begin VB.Form frmDuplicateWell 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Duplicate Well Security"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6150
   Icon            =   "frmDuplicateWell.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   6150
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnBrowse 
      Caption         =   "..."
      Height          =   375
      Index           =   1
      Left            =   5303
      TabIndex        =   7
      Top             =   1163
      Width           =   450
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   405
      Left            =   3158
      TabIndex        =   5
      Top             =   2475
      Width           =   1605
   End
   Begin VB.CommandButton btnCopy 
      Caption         =   "Copy Well Security"
      Height          =   405
      Left            =   1388
      TabIndex        =   4
      Top             =   2475
      Width           =   1605
   End
   Begin VB.CommandButton btnBrowse 
      Caption         =   "..."
      Height          =   375
      Index           =   0
      Left            =   5303
      TabIndex        =   3
      Top             =   608
      Width           =   450
   End
   Begin VB.Label lblToWell 
      BorderStyle     =   1  'Fixed Single
      Height          =   360
      Left            =   1403
      TabIndex        =   6
      Top             =   1170
      Width           =   3765
   End
   Begin VB.Label lblFromWell 
      BorderStyle     =   1  'Fixed Single
      Height          =   360
      Left            =   1403
      TabIndex        =   2
      Top             =   615
      Width           =   3765
   End
   Begin VB.Label Label2 
      Caption         =   "Copy To:"
      Height          =   255
      Left            =   458
      TabIndex        =   1
      Top             =   1223
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Copy From:"
      Height          =   255
      Left            =   405
      TabIndex        =   0
      Top             =   668
      Width           =   840
   End
End
Attribute VB_Name = "frmDuplicateWell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ##MODULE_SUMMARY This form is for duplicating well security from one well to another.
' ##MODULE_EXAMPLEINTRO None
' ##MODULE_REMARKS The user must select the well to copy security from and also the well
' ##MODULE_REMARKS to copy security to.

Option Explicit

' ## Public declarations
Public mstrDatabaseConnection As String

' ## Private declarations
Private mstrFromWellID As String
Private mstrToWellID As String


' ##SUMMARY Handles the event of clicking on a browse (for a well) button.
' ##RETURNS Nothing
' ##REMARKS The code actually loads another form for the user to select a well from.
' ##REMARKS It checks global variables in modMain for success and well details.
' ##EXAMPLEINTRO None
' ##PARAM Index The index of the button clicked on. Supplied by operating system.
Private Sub btnBrowse_Click(Index As Integer)
Dim strSelectedWell As String
    ' ## Display the list of wells to choose from
    Load frmSelectWell
    frmSelectWell.mstrDatabaseConnection = Me.mstrDatabaseConnection
    frmSelectWell.Show vbModal, Me
    
    ' ## Check if a selection was made
    If modMain.blnSelectedWellSuccess Then
        strSelectedWell = modMain.strSelectedWell
        Select Case Index
        Case 0:
            ' ## Assign the FROM WELL values
            mstrFromWellID = modMain.strSelectedWellID
            lblFromWell.Caption = strSelectedWell
        Case 1:
            ' ## Assign the TO WELL values
            mstrToWellID = modMain.strSelectedWellID
            lblToWell.Caption = strSelectedWell
        End Select
    End If
End Sub


' ##SUMMARY Cancel button has been clicked by user.
' ##RETURNS Nothing
' ##REMARKS Simply unloads the form.
' ##EXAMPLEINTRO None
Private Sub btnCancel_Click()
    Unload Me
End Sub


' ##SUMMARY Handles the Form Load event and prepares parts of the form.
' ##RETURNS Nothing
' ##REMARKS Simply sets the icon and clears the well strings.
' ##EXAMPLEINTRO None
Private Sub Form_Load()
    ' ## Set the icon (doesn't use bitmap data until runtime making dll size smaller)
    Me.Icon = frmModuleSecurity.Icon
    
    ' ## Initialize well values
    mstrFromWellID = ""
    mstrToWellID = ""
End Sub


' ##SUMMARY Copy Well Security button has been clicked by user.
' ##RETURNS Nothing
' ##REMARKS This subroutine will begin the process of copying well security.
' ##REMARKS It is the top level overview of the process making calls to other functions
' ##REMARKS to achieve the desired result. If successful, it will close the form.
' ##EXAMPLEINTRO None
Private Sub btnCopy_Click()
Dim blnResult As Boolean
Dim colUsers As New Collection

    ' ## Check that a well has been selected for both To and FROM.
    If (mstrFromWellID = "") Or (mstrToWellID = "") Then
        MsgBox "You must first select both a well to copy " & vbCrLf & _
               "security from and a well to copy security to.", vbInformation, "Both Wells Not Selected"
        Exit Sub
    End If
    
    ' ## Check that the TO and FROM wells are not the same.
    If mstrFromWellID = mstrToWellID Then
        MsgBox "Please check that the selected wells are different to each other.", vbInformation, "Selected Wells Identical"
        Exit Sub
    End If
    
    ' ## ........................................................
    ' ## Beginning copy process
    ' ## ........................................................
    
    ' ## Get a collection of user IDs from well
    blnResult = GetWellSecuritySettings(colUsers)

    If blnResult Then
        ' ## Delete all of the old (if any) well security settings
        DeleteWellSecuritySettings mstrToWellID
        
        ' ## Assign the new settings
        blnResult = SetWellSecuritySettings(colUsers)
        
        ' ## Copy the well module security settings
        CopyWellModuleSecurity
    End If
    
    ' ## Only close the form if copy successful.
    If blnResult Then Unload Me
End Sub



' ##SUMMARY Copies the well module security settings.
' ##RETURNS Nothing.
' ##REMARKS The well IDs are both taken from global variables.
Private Sub CopyWellModuleSecurity()
    ' ## Delete any existing module settings for the destination well
    DeleteWellModuleSecuritySettings mstrToWellID
    
    ' ## Copy module settings from source well
    
End Sub


' ##SUMMARY Gets the user IDs with access to a specific well.
' ##RETURNS Boolean value. True if successful, False otherwise.
' ##REMARKS The well ID is taken from a global variable. Test for the correct type of data
' ##REMARKS in this variable should have been completed prior to calling this function and
' ##REMARKS as such is not repeated here. Errors are caught and displayed in a message box.
' ##PARAM colUsers A collection that is used to store the resulting user IDs in.
Private Function GetWellSecuritySettings(ByRef colUsers As Collection) As Boolean
Dim strSQL As String
Dim rs_Recordset As ADODB.Recordset
Dim intCount As Integer

On Error GoTo Error_Handler

    ' ## Set the SQL query
    strSQL = "SELECT DISTINCT Sec_User FROM Well_User_Sec WHERE Well_ID = '" & mstrFromWellID & "'"
    
    ' ## Assign the ADO connection string
    ' ## Commented out for now as this form should use the same connection that was set
    ' ## in its parent form, frmWellSecurity. (RF - June 28 2006)
    'modMain.cnRweb.ConnectionString = Me.mstrDatabaseConnection
    
    ' ## Open the database
    modMain.RWEB_Open
    Set rs_Recordset = New ADODB.Recordset
    rs_Recordset.CursorLocation = adUseClient
    rs_Recordset.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    
    ' ## Clean up and close
    Set rs_Recordset.ActiveConnection = Nothing
    modMain.RWEB_Close
    
    ' ## Show result in debug
    If modMain.DEBUG_ON Then Debug.Print "db_Load_Projects: " & rs_Recordset.RecordCount & " records"
    
    ' ## Loop through all the results
    For intCount = 1 To rs_Recordset.RecordCount
        colUsers.Add rs_Recordset.Fields("Sec_User").Value
        rs_Recordset.MoveNext
    Next
    
    ' ## Clean up resources
    Set rs_Recordset = Nothing
    
    ' ## Exit function indicating success
    GetWellSecuritySettings = True
    Exit Function
    
Error_Handler:
    modMain.RWEB_Close
    MsgBox "An error occurred when getting security settings from the database." & _
           vbCrLf & vbCrLf & "Error number: " & Err.Number & _
           vbCrLf & Err.Description, vbInformation, "Error Getting Security"
    GetWellSecuritySettings = False
End Function



' ##SUMMARY Gets the user IDs with access to a specific well.
' ##RETURNS Nothing
' ##REMARKS The well ID is taken from a global variable. Test for the correct type of data
' ##REMARKS in this variable should have been completed prior to calling this function and
' ##REMARKS as such is not repeated here. Errors are caught and displayed in a message box.
' ##PARAM colUsers A collection that is used to store the resulting user IDs in.
Private Sub GetAndCopyModuleSecuritySettings()
Dim strSQL As String
Dim rs_Recordset As ADODB.Recordset
Dim intCount As Integer

On Error GoTo Error_Handler

    ' ## Set the SQL query
    strSQL = "SELECT * FROM tblSecurity_Module WHERE WellID = '" & mstrFromWellID & "'"
    
    ' ## Open the database
    modMain.RWEB_Open
    Set rs_Recordset = New ADODB.Recordset
    rs_Recordset.CursorLocation = adUseClient
    rs_Recordset.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    
    ' ## Clean up and close
    Set rs_Recordset.ActiveConnection = Nothing
    modMain.RWEB_Close
    
    ' ## Loop through all the results
    For intCount = 1 To rs_Recordset.RecordCount
        colUsers.Add rs_Recordset.Fields("Sec_User").Value
        rs_Recordset.MoveNext
    Next
    
    ' ## Clean up resources
    Set rs_Recordset = Nothing
    
    ' ## Exit function indicating success
    GetWellSecuritySettings = True
    Exit Sub
    
Error_Handler:
    modMain.RWEB_Close
    MsgBox "An error occurred when getting security settings from the database." & _
           vbCrLf & vbCrLf & "Error number: " & Err.Number & _
           vbCrLf & Err.Description, vbInformation, "Error Getting Security"
    GetWellSecuritySettings = False
End Sub


' ##SUMMARY Deletes any existing well security settings for a specific well.
' ##RETURNS Nothing
' ##REMARKS None
' ##PARAM strWellID The well ID to delete all security access settings from.
Private Sub DeleteWellSecuritySettings(ByVal strWellID As String)
Dim strSQL As String

    ' ## Set the SQL query
    strSQL = "DELETE FROM Well_User_Sec WHERE Well_ID = '" & strWellID & "'"
    
    ' ## Open the database
    modMain.RWEB_Open
    
    ' ## Execute the SQL query
    cnRweb.Execute strSQL
    
    ' ## Clean up and close
    modMain.RWEB_Close

End Sub


' ##SUMMARY Deletes any existing well module security settings for a specific well.
' ##RETURNS Nothing
' ##REMARKS This is really for clearing out any existing fine grain module settings
' ##REMARKS so that from a blank canvas we can copy settings from another well.
' ##PARAM strWellID The well ID to delete all security access settings from.
Private Sub DeleteWellModuleSecuritySettings(ByVal strWellID As String)
Dim strSQL As String

    ' ## Set the SQL query
    strSQL = "DELETE FROM tblSecurity_Module WHERE WellID = '" & strWellID & "'"
    
    ' ## Open the database
    modMain.RWEB_Open
    
    ' ## Execute the SQL query
    cnRweb.Execute strSQL
    
    ' ## Clean up and close
    modMain.RWEB_Close

End Sub


' ##SUMMARY Sets the well security settings.
' ##RETURNS Boolean value. True if successful, False otherwise.
' ##REMARKS The well ID is taken from a global variable. Test for the correct type of data
' ##REMARKS in this variable should have been completed prior to calling this function and
' ##REMARKS as such is not repeated here. Errors are caught and displayed in a message box.
' ##PARAM colUsers A collection that contains the user IDs to allow access to.
Private Function SetWellSecuritySettings(ByVal colUsers As Collection) As Boolean
Dim strSQL As String
Dim intCount As Integer

On Error GoTo DBERROR

    If colUsers.Count > 0 Then
        ' ## Open the connection and commence transaction
        RWEB_Open
        cnRweb.BeginTrans
        For intCount = 1 To colUsers.Count
            ' ## Set the SQL query
            strSQL = "INSERT INTO Well_User_Sec (Well_ID, Sec_User) VALUES ('" & mstrToWellID & "', '" & colUsers.Item(intCount) & "')"
            
            ' ## Execute the SQL query
            cnRweb.Execute strSQL
        Next
        
        ' ## Commit DB changes and close
        cnRweb.CommitTrans
        RWEB_Close
    End If
    
    ' ## Exit function indicating success
    SetWellSecuritySettings = True
    Exit Function
    
DBERROR:
    ' ## An error occurred so rollback changes, indicate failure and exit function.
    cnRweb.RollbackTrans
    RWEB_Close
    MsgBox "An error occurred when setting security in the database." & _
           vbCrLf & vbCrLf & "Error number: " & Err.Number & _
           vbCrLf & Err.Description, vbInformation, "Error Setting Security"
    SetWellSecuritySettings = False
End Function
