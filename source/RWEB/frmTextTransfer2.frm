VERSION 5.00
Begin VB.Form frmTextTransfer2 
   Caption         =   "Text Import"
   ClientHeight    =   1680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6105
   LinkTopic       =   "Form1"
   ScaleHeight     =   1680
   ScaleWidth      =   6105
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   45
      TabIndex        =   0
      Top             =   -45
      Width           =   6030
      Begin VB.CommandButton btnCancel 
         Caption         =   "Cancel"
         Height          =   585
         Left            =   1590
         TabIndex        =   3
         Top             =   960
         Width           =   1350
      End
      Begin VB.TextBox txtPath 
         Height          =   345
         Left            =   180
         TabIndex        =   2
         Top             =   495
         Width           =   5685
      End
      Begin VB.CommandButton btnExport 
         Caption         =   "Import"
         Height          =   585
         Left            =   3075
         TabIndex        =   1
         Top             =   960
         Width           =   1350
      End
      Begin VB.Label Label1 
         Caption         =   "Please Enter the path where you would like to save the exported data."
         Height          =   270
         Left            =   510
         TabIndex        =   4
         Top             =   195
         Width           =   5025
      End
   End
End
Attribute VB_Name = "frmTextTransfer2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancel_Click()
Unload frmTextTransfer2
End Sub

Private Sub btnExport_Click()

Dim AppAccess As Access.Application
Dim cnnDB As ADODB.Connection
Dim rstList As ADODB.Recordset
Dim strPath As String
Dim dbsWell As Database
Dim recPath As Recordset


Screen.MousePointer = vbHourglass
  ShowStatus ("Please wait, syncronizing database...")
  
If txtPath.Text = "" Then
   MsgBox "Please enter a target path.", 48, "Enter Path"
   txtPath.SetFocus
   Exit Sub
End If

strPath = txtPath.Text
If Right(strPath, 1) <> "\" Then
   strPath = strPath & "\"
End If

Set AppAccess = CreateObject("Access.Application")

AppAccess.OpenCurrentDatabase sDBPathName


   Set catdb = New ADOX.Catalog
   ' Open the catalog.
   catdb.ActiveConnection = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
                         "Data Source=" & sDBPathName

   ' Loop through all the tables, but not queries,
   ' and print their names and types.
     Set dbsWell = OpenDatabase(sDBPathName)
   For Each tbllist In catdb.Tables
     
       Set recPath = Workspaces(0).OpenDatabase(sDBPathName).OpenRecordset(tbllist.Name)
       recPath.Delete
      
       
       If tbllist.Type = "TABLE" Then
         AppAccess.DoCmd.TransferText acImportDelim, "", tbllist.Name, strPath & tbllist.Name & ".txt"
       End If
   
   Next

   Set catdb = Nothing
   Set AppAccess = Nothing
   Screen.MousePointer = vbDefault
 

End Sub

