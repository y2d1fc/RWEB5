VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form frmDocLinksAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Linked Document Details"
   ClientHeight    =   5685
   ClientLeft      =   555
   ClientTop       =   75
   ClientWidth     =   11415
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   16
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5685
   ScaleWidth      =   11415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Create &Link"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8670
      TabIndex        =   28
      ToolTipText     =   "Locate a file to create as a document link."
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4200
      TabIndex        =   27
      Top             =   5220
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5610
      TabIndex        =   26
      Top             =   5220
      Width           =   1215
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "&View Doc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10050
      TabIndex        =   25
      ToolTipText     =   "Open or view the document"
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame Frame4 
      Caption         =   "Document Details"
      Height          =   4635
      Left            =   5310
      TabIndex        =   10
      Top             =   510
      Width           =   6015
      Begin VB.CheckBox chkLock 
         Caption         =   "Lock details"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4620
         TabIndex        =   24
         Top             =   840
         Value           =   1  'Checked
         Width           =   1155
      End
      Begin VB.TextBox txtPath 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   255
         TabIndex        =   22
         Top             =   1710
         Width           =   4665
      End
      Begin VB.TextBox txtSize 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   100
         TabIndex        =   20
         Top             =   300
         Width           =   1995
      End
      Begin VB.TextBox txtDateCreated 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   100
         TabIndex        =   18
         Top             =   750
         Width           =   1995
      End
      Begin VB.TextBox txtName 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   255
         TabIndex        =   16
         Top             =   2190
         Width           =   4665
      End
      Begin VB.TextBox txtDesc 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   1170
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   3630
         Width           =   4695
      End
      Begin VB.TextBox txtAuthor 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   100
         TabIndex        =   5
         Top             =   3180
         Width           =   4665
      End
      Begin VB.TextBox txtTitle 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   100
         TabIndex        =   3
         Top             =   1230
         Width           =   4665
      End
      Begin VB.TextBox txtType 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   100
         TabIndex        =   4
         Top             =   2670
         Width           =   4665
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Path:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   23
         Top             =   1770
         Width           =   1095
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Size:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   30
         TabIndex        =   21
         Top             =   360
         Width           =   1125
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         Caption         =   "Date Created:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   30
         TabIndex        =   19
         Top             =   810
         Width           =   1125
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Name:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   17
         Top             =   2250
         Width           =   1095
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Description:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   3660
         Width           =   1035
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Author:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   3240
         Width           =   1035
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Title:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   12
         Top             =   1260
         Width           =   1065
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Doc Type:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   11
         Top             =   2730
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Document Category"
      Height          =   4635
      Left            =   120
      TabIndex        =   6
      Top             =   510
      Width           =   5055
      Begin VB.ListBox lstMinorCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2220
         IntegralHeight  =   0   'False
         ItemData        =   "frmDocLinksAE.frx":0000
         Left            =   2610
         List            =   "frmDocLinksAE.frx":0002
         TabIndex        =   2
         Top             =   1350
         Width           =   2295
      End
      Begin VB.ListBox lstMainCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2220
         IntegralHeight  =   0   'False
         ItemData        =   "frmDocLinksAE.frx":0004
         Left            =   150
         List            =   "frmDocLinksAE.frx":0006
         TabIndex        =   1
         Top             =   1350
         Width           =   2295
      End
      Begin VB.ComboBox cboPrimaryCat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmDocLinksAE.frx":0008
         Left            =   150
         List            =   "frmDocLinksAE.frx":000A
         TabIndex        =   0
         Text            =   "cboPrimaryCat"
         Top             =   630
         Width           =   2325
      End
      Begin VB.Label Label4 
         Caption         =   "Minor Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   9
         Top             =   1050
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Main Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   8
         Top             =   1050
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Primary Category"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   150
         TabIndex        =   7
         Top             =   390
         Width           =   1335
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   90
      Top             =   30
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      HelpCommand     =   3
      HelpContext     =   100
      HelpFile        =   "Pert.hlp"
      HelpKey         =   "F1"
   End
End
Attribute VB_Name = "frmDocLinksAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 16
Option Explicit

Private mvarDocId As String
Private PrimaryArr() As String
Private MainArr() As String
Private MinorArr() As String
Private mvarPrimaryId As String
Private mvarMainId As String
Private mvarMinorId As String

Private DataChanged As Boolean

Private mvarMode As Integer
Private mvarHoleID As String
Private mvarSourceTableName As String
Private mvarSourceKeyId As String

Private Const C_MODE_VIEW = 0
Private Const C_MODE_EDIT = 1

Public Property Let CatId(vData As String)
    mvarPrimaryId = vData
End Property
Public Property Let CatMainId(vData As String)
    mvarMainId = vData
End Property
Public Property Let CatMinorId(vData As String)
    mvarMinorId = vData
End Property

Public Property Let SourceKeyId(vData As String)
    mvarSourceKeyId = vData
End Property

Public Property Let SourceTableName(vData As String)
    mvarSourceTableName = vData
End Property

Public Property Let Hole(vData As String)
    mvarHoleID = vData
End Property

Public Property Let EditMode(vData As Integer)
    mvarMode = vData
End Property

Public Property Let DocId(vData As String)
    mvarDocId = vData
End Property

Public Property Get DocId() As String
    DocId = mvarDocId
End Property

Private Sub LoadLinkedDoc()
    Dim sSql As String
    Dim rs As ADODB.Recordset
    Dim i As Integer
    Dim tmpPrimaryId As String
    Dim tmpMainId As String
    Dim tmpMinorId As String
    
    On Error GoTo err_handler
        
    If mvarDocId = "" Then Exit Sub
        
    sSql = "SELECT LD.DocID, LD.WellID, LD.HoleID, MI.CatId, MI.CatMainID, MI.CatMinorID, LD.DateAdded, LD.SeqNo, " & _
           " LD.SourceID, LD.SourceName, LD.DocTitle, LD.DocName, LD.DocType, " & _
           " LD.DocPath , LD.DocAuthor, LD.DocDesc, LD.DocDateCreated, LD.DocSize " & _
           " FROM (Linked_Docs LD Inner Join LU_Doc_Cat_Minor MI On LD.CatMinorId = MI.CatMinorID) " & _
           " WHERE DocID = " & SqlChar(mvarDocId)

    RWEB_Open
    Set rs = New ADODB.Recordset
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    If Not rs.EOF Then
        
    
        If Not IsNull(rs.fields("DocTitle").value) Then
            txtTitle.Text = rs.fields("DocTitle").value
            txtTitle.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocPath").value) Then
            txtPath.Text = rs.fields("DocPath").value
            txtPath.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocName").value) Then
            txtName.Text = rs.fields("DocName").value
            txtName.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocType").value) Then
            txtType.Text = rs.fields("DocType").value
            txtType.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocSize").value) Then
            txtSize.Text = rs.fields("DocSize").value
            txtSize.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocDateCreated").value) Then
            If IsDate(rs.fields("DocDateCreated").value) Then
                txtDateCreated.Text = Format(rs.fields("DocDateCreated").value, "dd-Mmm-yyyy")
            Else
                txtDateCreated.Text = rs.fields("DocDateCreated").value
            End If
            txtDateCreated.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocAuthor").value) Then
            txtAuthor.Text = rs.fields("DocAuthor").value
            txtAuthor.DataChanged = False
        End If
        If Not IsNull(rs.fields("DocDesc").value) Then
            txtDesc.Text = rs.fields("DocDesc").value
            txtDesc.DataChanged = False
        End If
        
        
                'Setup categories
        tmpPrimaryId = rs.fields("CatID").value
        tmpMainId = rs.fields("CatMainID").value
        tmpMinorId = rs.fields("CatMinorID").value
        
        For i = 0 To UBound(PrimaryArr)
            If PrimaryArr(i) = tmpPrimaryId Then
                cboPrimaryCat.ListIndex = i
                Exit For
            End If
        Next i
        For i = 0 To UBound(MainArr)
            If MainArr(i) = tmpMainId Then
                lstMainCat.ListIndex = i
                Exit For
            End If
        Next i
        For i = 0 To UBound(MinorArr)
            If MinorArr(i) = tmpMinorId Then
                lstMinorCat.ListIndex = i
                Exit For
            End If
        Next i
        cboPrimaryCat.DataChanged = False
        lstMainCat.DataChanged = False
        lstMinorCat.DataChanged = False

    End If
    
    DataChanged = False
    
    If Not rs.State = adStateClosed Then rs.Close
    
exit_sub:
    If Not rs Is Nothing Then
        If rs.State <> adStateClosed Then rs.Close
    End If
    RWEB_Close
     
    Set rs = Nothing
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadLinkedDoc"
    Resume exit_sub
    
End Sub

Private Function SaveLinkedDoc() As Boolean

    Dim sSql As String
    Dim rs As ADODB.Recordset
    Dim ConDepth As Double
    Dim numitems As Integer
    Dim SeqNo As Long
    
    On Error GoTo err_handler
 
    SaveLinkedDoc = False
    
    If mvarDocId = "" Then
    
        'Get new sequence no. for document related to current holeid.
        sSql = "SELECT MAX(SeqNo) as MaxSeqNo FROM Linked_Docs WHERE HoleID = " & SqlChar(mvarHoleID)
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        RWEB_Open
        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set rs.ActiveConnection = Nothing
        RWEB_Close
         
        If IsNull(rs.fields("MaxSeqNo")) Then
             SeqNo = 1
        Else
             SeqNo = rs.fields("MaxSeqNo").value + 1
        End If
        Set rs = Nothing
    
    
        sSql = "INSERT INTO Linked_Docs " & _
                " ( DocID, WellID, HoleID, CatMinorID, DateAdded, SourceID, SourceName, DocTitle, " & _
                "   DocName, DocType, DocPath, DocAuthor, DocDesc, DocDateCreated, " & _
                "   LastEdited, EditedBy, AddedBy, DocSize, SeqNo ) " & _
                " VALUES ("
        'DocID is automatically generated GUID
        sSql = sSql & SqlChar(CreateGUID) & ", "
        sSql = sSql & SqlChar(Current.Well.ID) & ", "
        sSql = sSql & SqlChar(mvarHoleID) & ", "
        sSql = sSql & SqlChar(MinorArr(lstMinorCat.ListIndex)) & ", "
        
        'SeqNo is automatically generated DateTime (a Timestamp of creation on server)
        'DataAdded
        sSql = sSql & SqlChar(Format(Now(), "dd-MMM-yyyy HH:nn:ss")) & ", "
        
        sSql = sSql & IIf(Len(mvarSourceKeyId) = 0, "NULL", SqlChar(mvarSourceKeyId)) & ", "
        sSql = sSql & IIf(Len(mvarSourceTableName) = 0, "NULL", SqlChar(mvarSourceTableName)) & ", "
        sSql = sSql & SqlChar(txtTitle.Text) & ", "
        sSql = sSql & SqlChar(txtName.Text) & ", "
        sSql = sSql & SqlChar(txtType.Text) & ", "
        sSql = sSql & SqlChar(txtPath.Text) & ", "
        sSql = sSql & SqlChar(txtAuthor.Text) & ", "
        sSql = sSql & SqlChar(txtDesc.Text) & ", "
        sSql = sSql & IIf(Len(txtDateCreated.Text) = 0, "NULL", SqlChar(Format(txtDateCreated.Text, "dd-MMM-yyyy"))) & ", "
        sSql = sSql & "NULL, " 'Need to set up Users
        sSql = sSql & "NULL, " 'Need to set up Users
        sSql = sSql & "NULL, " 'Need to set up Users
        sSql = sSql & SqlChar(txtSize.Text) & ", "
        sSql = sSql & SeqNo
        sSql = sSql & ")"
        
    Else
        
        If lstMinorCat.DataChanged Then sSql = sSql & "CatMinorID = " & SqlChar(MinorArr(lstMinorCat.ListIndex))
        If txtSize.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocSize = " & SqlChar(txtSize.Text)
        End If
        If txtTitle.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocTitle = " & SqlChar(txtTitle.Text)
        End If
        If txtName.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocName = " & SqlChar(txtName.Text)
        End If
        If txtType.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocType = " & SqlChar(txtType.Text)
        End If
        If txtPath.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocPath = " & SqlChar(txtPath.Text)
        End If
        If txtAuthor.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocAuthor = " & SqlChar(txtAuthor.Text)
        End If
        If txtDesc.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
            sSql = sSql & "DocDesc = " & SqlChar(txtDesc.Text)
        End If
        If txtDateCreated.DataChanged Then
            If Len(sSql) > 0 Then sSql = sSql & ", "
             sSql = sSql & "DocDateCreated = " & IIf(Len(txtDateCreated.Text) = 0, "NULL", SqlChar(Format(txtDateCreated.Text, "dd-MMM-yyyy")))
        End If
        
        sSql = sSql & " WHERE DocID = " & SqlChar(mvarDocId)
    
        sSql = "UPDATE Linked_Docs SET " & sSql
    End If
    
    RWEB_Open
    cnRweb.Execute sSql
    
    If mvarDocId = "" Then
        
        'Get the Id for the newly created linked Doc if no errors
        Set rs = New ADODB.Recordset
        sSql = "SELECT DocID FROM Linked_Docs WHERE DateAdded = (SELECT Max(DateAdded) FROM Linked_Docs)"
        rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        If Not rs.EOF Then
            mvarDocId = rs.fields("DocID").value
        End If
        rs.Close
    
    End If

    SaveLinkedDoc = True
    
exit_sub:
    RWEB_Close
    Set rs = Nothing
    Exit Function
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveLinkedDocs"
    Resume exit_sub
Resume
End Function
        
Public Sub InitialiseForm()
    Dim sSql As String
    
    On Error GoTo err_handler
    
    
    If mvarDocId = "" Then
        'New Linked Doc
    
        frmDocLinksAE.Caption = "Add Linked Document"
        
    Else
        'Editing exsiting Lesson Learnt
        
        frmDocLinksAE.Caption = "Edit Linked Document"
    
        'Populate controls based on info
        LoadLinkedDoc
    End If
   
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".InitialiseForm"
  Resume exit_sub
    
End Sub

Private Sub SetupPrimaryCatCombo()
    Dim rsPrimary As ADODB.Recordset
    Dim sSql As String

    On Error GoTo err_handler
 
    sSql = "SELECT CatID,CatName " _
        & " FROM LU_Doc_Cat_Primary " _
        & " ORDER BY CatSeqNo"
        
    Set rsPrimary = New ADODB.Recordset
    RWEB_Open
    rsPrimary.CursorLocation = adUseClient
    rsPrimary.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsPrimary.ActiveConnection = Nothing
    RWEB_Close
    
    cboPrimaryCat.Clear
    
    'Reset Primary Array (holds guids against names)
    ReDim PrimaryArr(0)
    
    Do While Not rsPrimary.EOF
      If Not IsNull(rsPrimary.fields("CatID").value) Then
            cboPrimaryCat.AddItem rsPrimary.fields("CatName").value
            PrimaryArr(UBound(PrimaryArr)) = rsPrimary.fields("CatId").value
            ReDim Preserve PrimaryArr(UBound(PrimaryArr) + 1)
      End If
      
      rsPrimary.MoveNext
    Loop
    
exit_sub:
    
    If Not (rsPrimary Is Nothing) Then Set rsPrimary = Nothing
    RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupPrimaryCatCombo"
    Resume exit_sub
    
End Sub
    
Private Sub SetupMainCatList()
    Dim rsMain As ADODB.Recordset
    Dim sSql As String
    
    On Error GoTo err_handler
 
   'First build Main Category list for lookup
    sSql = "SELECT CatMainID,CatMainName " _
        & " FROM LU_Doc_Cat_Main " _
        & " WHERE CatID = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMainSeqNo"
        
    Set rsMain = New ADODB.Recordset
    RWEB_Open
    
    rsMain.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMain.ActiveConnection = Nothing
    RWEB_Close
   
    lstMainCat.Clear
    ReDim MainArr(0)
    
    If rsMain.State <> adStateClosed Then
        Do While Not rsMain.EOF
            If Not IsNull(rsMain.fields("CatMainId").value) Then
                lstMainCat.AddItem rsMain.fields("CatMainName").value
                MainArr(UBound(MainArr)) = rsMain.fields("CatMainId").value
                ReDim Preserve MainArr(UBound(MainArr) + 1)
            End If
            rsMain.MoveNext
        Loop
    End If
    
    'Clear the Minor Category List because it could now be incorrect.
    lstMinorCat.Clear
    
exit_sub:
    
    If Not (rsMain Is Nothing) Then
        Set rsMain = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupMainCatList"
    Resume exit_sub
    
End Sub

Private Sub SetupMinorCatList()
    Dim rsMinor As ADODB.Recordset
    Dim sSql As String
    
    On Error GoTo err_handler
 
   'First build Minor Category list for lookup
    sSql = "SELECT CatMinorID,CatMinorName " _
        & " FROM LU_Doc_Cat_Minor " _
        & " WHERE CatMainID = " & SqlChar(mvarMainId) & " AND CatId = " & SqlChar(mvarPrimaryId) _
        & " ORDER BY CatMinorSeqNo"
        
    Set rsMinor = New ADODB.Recordset
    RWEB_Open
    
    rsMinor.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsMinor.ActiveConnection = Nothing
    RWEB_Close
   
    lstMinorCat.Clear
    ReDim MinorArr(0)
    
    If rsMinor.State <> adStateClosed Then
        Do While Not rsMinor.EOF
            If Not IsNull(rsMinor.fields("CatMinorId").value) Then
                lstMinorCat.AddItem rsMinor.fields("CatMinorName").value
                MinorArr(UBound(MinorArr)) = rsMinor.fields("CatMinorId").value
                ReDim Preserve MinorArr(UBound(MinorArr) + 1)
            End If
            rsMinor.MoveNext
        Loop
    End If
    
exit_sub:
    
    If Not (rsMinor Is Nothing) Then
        Set rsMinor = Nothing
    End If
    
   RWEB_Close
    
    Exit Sub
  
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupMinorCatList"
    Resume exit_sub
    
End Sub
Private Sub cboPrimaryCat_Click()
  
    If (cboPrimaryCat.ListIndex >= 0) And (PrimaryArr(cboPrimaryCat.ListIndex) <> mvarPrimaryId) Then
        DataChanged = True
        mvarPrimaryId = PrimaryArr(cboPrimaryCat.ListIndex)
        
        'Reset the Main Category list in grid
        mvarMainId = 0
        SetupMainCatList
    
    End If

End Sub

Private Sub chkFollowUp_Click()
    DataChanged = True
End Sub


Private Sub chkLock_Click()
    LockDetails chkLock.value
End Sub

Private Sub cmdBrowse_Click()
    Dim fileinfo() As Variant
    
    If Len(txtPath.Text) > 0 Then
        'Will try to go to the path - if not able to just opens wherever last looked
        CommonDialog1.InitDir = txtPath.Text
    End If
    CommonDialog1.Filter = "All Files (*.*)|*.*|Text Files (*.txt)|*.txt|Word Files (*.doc)|*.doc|HTML Files (*.htm)|*.htm"
    CommonDialog1.DialogTitle = "Locate The Document that you want to create a link to."
    CommonDialog1.Flags = cdlOFNHideReadOnly Or cdlOFNPathMustExist Or cdlOFNLongNames
    
    'Display the Open dialog box.
    CommonDialog1.ShowOpen
    If Len(CommonDialog1.FileName) > 0 Then
        txtName.Text = CommonDialog1.FileTitle
        txtPath.Text = CommonDialog1.FileName
    
        fileinfo = GetFilesInfo(CommonDialog1.FileName, False)
        If UBound(fileinfo, 2) > 0 Then
            txtDateCreated.Text = fileinfo(2, 1)
            txtSize.Text = fileinfo(1, 1) & " bytes"
            txtType.Text = fileinfo(7, 1)
        End If
        LockDetails True
    End If
End Sub
Private Sub LockDetails(opt As Boolean)

    txtSize.Enabled = Not opt
    txtDateCreated.Enabled = Not opt
    txtPath.Enabled = Not opt
    txtName.Enabled = Not opt
    txtType.Enabled = Not opt
    
    chkLock.value = IIf(opt = False, 0, 1)
End Sub
Private Sub cmdCancel_Click()
    
    If DataChanged Then
        If MsgBox("Changes have been made.  Do you want to lose the changes?", vbQuestion + vbYesNo, "Lose Changes") = vbNo Then
            GoTo exit_sub
        End If
    End If
        
    Screen.MousePointer = vbHourglass
    
    mvarDocId = ""
    Unload Me

    
exit_sub:
    Screen.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdCancel_Click"
    Resume exit_sub
    
End Sub

Private Sub cmdOK_Click()
    On Error GoTo err_handler
    
     Screen.MousePointer = vbHourglass

    'If no changes then just unload form
    If Not DataChanged Then
        Unload Me
        GoTo exit_sub
    End If
    
    'Changes made - validate
    If lstMainCat.ListIndex = -1 Then
        MsgBox "Please select a Main Category for Document Link.", vbOK, "Input Error"
        lstMainCat.SetFocus
        GoTo exit_sub
    End If
    
    If lstMinorCat.ListIndex = -1 Then
        MsgBox "Please select a Minor Category for Document Link.", vbOK, "Input Error"
        lstMinorCat.SetFocus
        GoTo exit_sub
    End If
            
    If Len(txtTitle.Text) = 0 Then
        MsgBox "Please enter a document title.", vbOK, "Input Error"
        txtTitle.SetFocus
        GoTo exit_sub
    End If
        
    If Len(txtPath.Text) = 0 Then
        MsgBox "Please enter a document path.", vbOK, "Input Error"
        txtPath.SetFocus
        GoTo exit_sub
    End If
        
    If Len(txtName.Text) = 0 Then
        MsgBox "Please enter a document name.", vbOK, "Input Error"
        txtName.SetFocus
        GoTo exit_sub
    End If
            
    If Len(txtType.Text) = 0 Then
        MsgBox "Please enter a document type.", vbOK, "Input Error"
        txtType.SetFocus
        GoTo exit_sub
    End If
            
    If Len(txtDateCreated.Text) > 0 Then
        If Not IsDate(txtDateCreated.Text) Then
            MsgBox "Please enter a valid creation date for document.", vbOK, "Input Error"
            txtDateCreated.SetFocus
            GoTo exit_sub
        End If
    End If
    
    'Check the Path is Valid
    Dim newPathName As String
    If InStr(txtPath.Text, ":\") > 0 Then
        If Not GetUNCName(txtPath.Text, newPathName) Then
            MsgBox "Either the Path entered is not a network drive or the linked document is not in a shared local path."
            chkLock.value = False
            txtPath.SetFocus
            txtPath.SelStart = 1
            txtPath.SelLength = Len(txtPath.Text)
            GoTo exit_sub
        Else
            txtPath.Text = newPathName
        End If
    End If
            
    'All ok - now save as new record
    If SaveLinkedDoc Then
        Unload Me
    Else
        MsgBox "Unable to save Linked Document please check you have entered valid information", vbOK, "Input Error"
    End If
    
exit_sub:
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdOK_Click"
    Resume exit_sub
    
End Sub

Private Sub cmdView_Click()
    If Len(txtPath.Text) = 0 Then Exit Sub
    
   If Not RunShellExecute("Open", txtPath.Text, 0&, 0&, SW_SHOWNORMAL) Then
        MsgBox "Unable to display the document using the given path. Please check it is valid.", vbInformation, "Incorrect Path"
   End If
End Sub

Private Sub Form_Initialize()
    mvarMode = C_MODE_EDIT
End Sub

Private Sub Form_Load()
    Dim i As Integer
    
    Screen.MousePointer = vbHourglass
    
    FontFormControls Me
    
    DataChanged = False
    
    ReDim MainArr(0)
    ReDim MinorArr(0)
    
    'Set up Form with Defaults
    SetupPrimaryCatCombo
    
    
    ' If form open in view only mode disable all controls
    If mvarMode = C_MODE_VIEW Then
'        Frame1.Enabled = False
'        Frame4.Enabled = False
'        cmdBrowse.Enabled = False

         'Set View access security
        LockFormControls Me
        cmdCancel.Enabled = True
        
        cmdView.Enabled = True
        cboPrimaryCat.Enabled = True
        cboPrimaryCat.Locked = True
        
    End If
    
    
    If mvarDocId <> "" Then
        LoadLinkedDoc
        LockDetails chkLock.value
    Else
        chkLock.value = 0
        
        'Setup categories
        If Len(mvarPrimaryId) > 0 Then
            For i = 0 To UBound(PrimaryArr)
                If PrimaryArr(i) = mvarPrimaryId Then
                    cboPrimaryCat.ListIndex = i
                    SetupMainCatList
                    Exit For
                End If
            Next i
            
            If Len(mvarMainId) > 0 Then
                For i = 0 To UBound(MainArr)
                    If MainArr(i) = mvarMainId Then
                        lstMainCat.ListIndex = i
                        SetupMinorCatList
                        Exit For
                    End If
                Next i
                
                If Len(mvarMinorId) > 0 Then
                
                    For i = 0 To UBound(MinorArr)
                        If MinorArr(i) = mvarMinorId Then
                            lstMinorCat.ListIndex = i
                            Exit For
                        End If
                    Next i
                
                End If
            
            End If
        
        End If
        
        cboPrimaryCat.DataChanged = False
        lstMainCat.DataChanged = False
        lstMinorCat.DataChanged = False
        
    End If
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub lstMainCat_Click()
    
    If (lstMainCat.ListIndex >= 0) And (MainArr(lstMainCat.ListIndex) <> mvarMainId) Then
        DataChanged = True
        mvarMainId = MainArr(lstMainCat.ListIndex)
        
        'Reset the minor category list
        mvarMinorId = 0
        SetupMinorCatList
    End If

End Sub



Private Sub lstMinorCat_Click()

    If (lstMinorCat.ListIndex >= 0) And (MinorArr(lstMinorCat.ListIndex) <> mvarMinorId) Then
        DataChanged = True
        mvarMinorId = MinorArr(lstMinorCat.ListIndex)
    End If

End Sub


Private Sub txtName_Change()
    DataChanged = True

End Sub


Private Sub txtSize_Change()
    DataChanged = True

End Sub

Private Sub txtTitle_Change()
    DataChanged = True
End Sub

Private Sub txtPath_Change()
    DataChanged = True
End Sub

Private Sub txtDesc_Change()
    DataChanged = True
End Sub

Private Sub txtDateCreated_Change()
    DataChanged = True
End Sub

Private Sub txtAuthor_Change()
    DataChanged = True
End Sub

Private Sub txtType_Change()
    DataChanged = True
End Sub

