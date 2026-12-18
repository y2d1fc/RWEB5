VERSION 5.00
Begin VB.Form frmTextTransfer 
   Caption         =   "Text Transfer"
   ClientHeight    =   2205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   ScaleHeight     =   2205
   ScaleWidth      =   7185
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnExport 
      Caption         =   "Export"
      Height          =   585
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   1350
   End
End
Attribute VB_Name = "frmTextTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnExport_Click()

'Dim AppAccess As Access.Application
'Dim cnnDB As ADODB.Connection
'Dim rstList As ADODB.Recordset
'
'Set AppAccess = CreateObject("Access.Application")
'
'AppAccess.OpenCurrentDatabase sDBPath
'
'
'   Set catDB = New ADOX.Catalog
'   ' Open the catalog.
'   cat.ActiveConnection = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
'                         "Data Source=" & sDBPath
'
'   ' Loop through all the tables, but not queries,
'   ' and print their names and types.
'   For Each tblList In catDB.Tables
'      If tblList.Type <> "VIEW" Then
'         AppAccess.DoCmd.TransferText acExportDelim, "", tblList.Name, "D:\temp\" & tblList.Name & ".txt"
'         'Debug.Print tblList.Name & vbTab & tblList.Type
'      End If
'   Next
'
'   Set catDB = Nothing
'   Set AppAccess = Nothing
'
'
'
'
'
'
'
'
'   Set cnnDB = New ADODB.Connection
'
'   ' Open the connection.
'   With cnnDB
'      .Provider = "Microsoft.Jet.OLEDB.4.0"
'      .Open strDBPath
'   End With
'
'   ' Open the tables schema rowset.
'   Set rstList = cnnDB.OpenSchema(adSchemaTables)
'
'   ' Loop through the results and print the
'   ' names and types in the Immediate pane.
'   With rstList
'      Do While Not .EOF
'         If .Fields("TABLE_TYPE") <> "VIEW" Then
'            Debug.Print .Fields("TABLE_NAME") & vbTab & _
'               .Fields("TABLE_TYPE")
'         End If
'         .MoveNext
'      Loop
'   End With
'   cnnDB.Close
'   Set cnnDB = Nothing
'
'
'
'
'
'
'
'
End Sub
