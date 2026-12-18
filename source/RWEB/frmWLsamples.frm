VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmWLsamples 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Wireline Pressure Sample Data"
   ClientHeight    =   8205
   ClientLeft      =   45
   ClientTop       =   195
   ClientWidth     =   9600
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8205
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete Current Sample..."
      Height          =   375
      Left            =   5400
      TabIndex        =   36
      Top             =   7680
      Width           =   2175
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add New Sample..."
      Height          =   375
      Left            =   3120
      TabIndex        =   35
      Top             =   7680
      Width           =   2175
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   8280
      TabIndex        =   11
      Top             =   7680
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7575
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   9375
      Begin VB.Frame Frame3 
         Caption         =   "Sample Recoveries"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4935
         Left            =   240
         TabIndex        =   34
         Top             =   2520
         Width           =   8895
         Begin TrueDBGrid80.TDBGrid TDBGrid1 
            Height          =   1452
            Left            =   120
            OleObjectBlob   =   "frmWLsamples.frx":0000
            TabIndex        =   8
            Top             =   240
            Width           =   8652
         End
         Begin TrueDBGrid80.TDBGrid TDBGrid3 
            Height          =   1455
            Left            =   120
            OleObjectBlob   =   "frmWLsamples.frx":5B6A
            TabIndex        =   10
            Top             =   3360
            Width           =   8655
         End
         Begin TrueDBGrid80.TDBGrid TDBGrid2 
            Height          =   1455
            Left            =   120
            OleObjectBlob   =   "frmWLsamples.frx":CCB4
            TabIndex        =   9
            Top             =   1800
            Width           =   8655
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Sample Point Summary Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2295
         Left            =   240
         TabIndex        =   12
         Top             =   120
         Width           =   8895
         Begin MSComCtl2.DTPicker dtpSDate 
            Height          =   375
            Left            =   1320
            TabIndex        =   0
            Top             =   1080
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   661
            _Version        =   393216
            Format          =   24576001
            CurrentDate     =   36766
         End
         Begin VB.TextBox Text2 
            DataField       =   "Comments"
            Height          =   375
            Index           =   4
            Left            =   1320
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   6
            Top             =   1800
            Width           =   7215
         End
         Begin VB.TextBox Text2 
            DataField       =   "ChamberSize"
            Height          =   375
            Index           =   3
            Left            =   6720
            MaxLength       =   25
            TabIndex        =   5
            Top             =   1440
            Width           =   1815
         End
         Begin VB.TextBox Text2 
            DataField       =   "ChamberNumber"
            Height          =   375
            Index           =   2
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   3
            Top             =   1440
            Width           =   1215
         End
         Begin VB.TextBox Text2 
            DataField       =   "SampleNumber"
            Height          =   375
            Index           =   1
            Left            =   1320
            MaxLength       =   25
            TabIndex        =   1
            Top             =   1440
            Width           =   1335
         End
         Begin VB.TextBox Text2 
            DataField       =   "ChamberPressurepsig"
            DataSource      =   "dsSamples"
            Height          =   375
            Index           =   0
            Left            =   3960
            TabIndex        =   2
            Top             =   1080
            Width           =   1215
         End
         Begin VB.ComboBox cboSampleType 
            DataField       =   "SampleType"
            Height          =   315
            ItemData        =   "frmWLsamples.frx":145E2
            Left            =   6720
            List            =   "frmWLsamples.frx":145EC
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1080
            Width           =   1815
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   1
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   240
            Width           =   2220
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   2
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   27
            Top             =   240
            Width           =   780
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   3
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   480
            Width           =   1380
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   4
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   720
            Width           =   1260
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   5
            Left            =   4800
            Locked          =   -1  'True
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   240
            Width           =   1260
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   8
            Left            =   4800
            Locked          =   -1  'True
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   480
            Width           =   1000
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   9
            Left            =   7440
            Locked          =   -1  'True
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   480
            Width           =   1400
         End
         Begin VB.TextBox Text1 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   200
            Index           =   10
            Left            =   7440
            Locked          =   -1  'True
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   240
            Width           =   1400
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Comments:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   37
            Top             =   1920
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Chamber Size:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   3
            Left            =   5280
            TabIndex        =   33
            Top             =   1560
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Chamber #:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   2
            Left            =   2760
            TabIndex        =   32
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Sample #:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   31
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Tank Surf. Pressure:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   2880
            TabIndex        =   30
            Top             =   1080
            Width           =   975
         End
         Begin VB.Line Line1 
            X1              =   2760
            X2              =   6480
            Y1              =   960
            Y2              =   960
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Sample Type:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   1
            Left            =   5160
            TabIndex        =   29
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Tool String:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   3480
            TabIndex        =   23
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "Run #:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   480
            TabIndex        =   22
            Top             =   720
            Width           =   735
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Suite #:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   240
            TabIndex        =   21
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Well Name:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Date:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   360
            TabIndex        =   19
            Top             =   1200
            Width           =   855
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Temperature:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   5760
            TabIndex        =   15
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            Caption         =   "Shut In Pressure:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   5760
            TabIndex        =   14
            Top             =   480
            Width           =   1575
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Sample Depth:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3120
            TabIndex        =   13
            Top             =   480
            Width           =   1575
         End
      End
   End
End
Attribute VB_Name = "frmWLsamples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private lWPDAuto As Long
Private lWSAuto As Long
Private db As dao.Database
Private rs_Samples As dao.Recordset
Private rs_HCS As dao.Recordset
Private rs_Gas As dao.Recordset
Private rs_Water As dao.Recordset
Private MaxRow1 As Long
Private MaxRow2 As Long
Private MaxRow3 As Long
Private MaxCol1 As Integer
Private MaxCol2 As Integer
Private MaxCol3 As Integer


Private Sub SetupFields()
On Error GoTo err_handler

' populates sample header fields

  dtpSDate = IIf(IsNull(rs_Samples![SampleDate]), Date, rs_Samples![SampleDate])
  Text2(0) = IIf(IsNull(rs_Samples![ChamberPressurepsig]), "", rs_Samples![ChamberPressurepsig])
  Text2(1) = IIf(IsNull(rs_Samples![SampleNumber]), "", rs_Samples![SampleNumber])
  Text2(2) = IIf(IsNull(rs_Samples![ChamberNumber]), "", rs_Samples![ChamberNumber])
  Text2(3) = IIf(IsNull(rs_Samples![ChamberSize]), "", rs_Samples![ChamberSize])
  Text2(4) = IIf(IsNull(rs_Samples![Comments]), "", rs_Samples![Comments])
  
  If IsNull(rs_Samples![SampleType]) Then
    cboSampleType.ListIndex = -1
  Else
    cboSampleType = rs_Samples![SampleType]
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please Contact Stenning Group.  Error " & Err.Number & " from form frmWLSamples.SetupFields: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from form frmWLSamples.SetupFields: " & Err.Description
  Resume exit_sub
        
End Sub
Private Sub SetupGrids()
On Error GoTo err_handler
   
' populates data grids for hydrocarbons, gas and water samples
    
  Dim sSQL As String


  lWSAuto = rs_Samples![WSAuto]
  
  sSQL = "SELECT * From [tblWLHCSamples]" _
    & " WHERE ((([tblWLHCSamples].WSAuto)= " & lWSAuto & "))"
  Set rs_HCS = db.OpenRecordset(sSQL, dbOpenDynaset)

  sSQL = "SELECT * From [tblWLGSamples]" _
    & " WHERE ((([tblWLGSamples].WSAuto)= " & lWSAuto & "))"
  Set rs_Gas = db.OpenRecordset(sSQL, dbOpenDynaset)
  
  sSQL = "SELECT * From [tblWLWSamples]" _
    & " WHERE ((([tblWLWSamples].WSAuto)= " & lWSAuto & "))"
  Set rs_Water = db.OpenRecordset(sSQL, dbOpenDynaset)
  
  On Error Resume Next
  rs_HCS.MoveLast
  rs_Gas.MoveLast
  rs_Water.MoveLast
  On Error GoTo err_handler
  
  MaxCol1 = 10   'tdbgrid1
  MaxCol2 = 15   'tdbgrid2
  MaxCol3 = 14   'tdbgrid3

  MaxRow1 = rs_HCS.RecordCount
  TDBGrid1.Rebind
  If MaxRow1 > 0 Then _
    TDBGrid1.Bookmark = MakeBookmark(rs_HCS.AbsolutePosition - abs_Start)
  
  MaxRow2 = rs_Gas.RecordCount
  TDBGrid2.Rebind
  If MaxRow2 > 0 Then _
    TDBGrid2.Bookmark = MakeBookmark(rs_Gas.AbsolutePosition - abs_Start)
    
  MaxRow3 = rs_Water.RecordCount
  TDBGrid3.Rebind
  If MaxRow3 > 0 Then _
    TDBGrid3.Bookmark = MakeBookmark(rs_Water.AbsolutePosition - abs_Start)
    
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please Contact Stenning Group.  Error " & Err.Number & " from form frmWLSamples.SetupGrids: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from form frmWLSamples.SetupGrids: " & Err.Description
  Resume exit_sub
      
End Sub

Private Function DeleteRow1(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, Index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow1 Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow1 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow1 = MaxRow1 - 1
    
    rs_HCS.AbsolutePosition = Index
    rs_HCS.Delete
    DeleteRow1 = True
    
' Calibrate scroll bars based on new dataset size
    TDBGrid1.ApproxCount = MaxRow1
    
exit_function:
  Exit Function
  
err_handler:
  MsgBox "Please Contact Stenning Group.  Error " & Err.Number & " from form frmWLSamples.DeleteRow1: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from form frmWLSamples.DeleteRow1: " & Err.Description
  Resume exit_function
  
End Function
Private Function getuserdata1(Bookmark As Variant, Col As Integer) As Variant
    Dim Index As Long
    Dim bm As Variant
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)

    
    If Index < 0 Or Index >= MaxRow1 Or _
        Col < 0 Or Col >= MaxCol1 Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        getuserdata1 = Null
    Else
        On Error Resume Next
        bm = rs_HCS.Bookmark
        On Error GoTo err_handler
        
        rs_HCS.AbsolutePosition = Index
      
        Select Case Col
            Case 0
              getuserdata1 = IIf(IsNull(rs_HCS![Sample Type]), "", rs_HCS![Sample Type])
            Case 1
              getuserdata1 = IIf(IsNull(rs_HCS![SampleNo]), "", rs_HCS![SampleNo])
            Case 2
              getuserdata1 = IIf(IsNull(rs_HCS![volume]), "", rs_HCS![volume])
            Case 3
              getuserdata1 = IIf(IsNull(rs_HCS![pp]), "", rs_HCS![pp])
            Case 4
              getuserdata1 = IIf(IsNull(rs_HCS![api]), "", rs_HCS![api])
            Case 5
              getuserdata1 = IIf(IsNull(rs_HCS![gor]), "", rs_HCS![gor])
            Case 6
              getuserdata1 = IIf(IsNull(rs_HCS![colour]), "", rs_HCS![colour])
            Case 7
              getuserdata1 = IIf(IsNull(rs_HCS![fluor]), "", rs_HCS![fluor])
            Case 8
              getuserdata1 = IIf(IsNull(rs_HCS![cgr]), "", rs_HCS![cgr])
            Case 9
              getuserdata1 = IIf(IsNull(rs_HCS![Comments]), "", rs_HCS![Comments])
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_HCS.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
  If Err.Number = 3265 Then
    MsgBox "Error " & Err.Number & " from frmWLSamples.getuserdata1:  " & Err.Description & "Grid column " & Col, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata1:  " & Err.Description & "Grid column " & Col
  Else
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.getuserdata1:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata1:  " & Err.Description
  End If
  Resume exit_function
  
End Function
Private Function GetNewBookmark1() As Variant

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark1 = MakeBookmark(MaxRow1 + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow1 = MaxRow1 + 1
    
    
' Add a new row to the dataset
    rs_HCS.AddNew
    rs_HCS![WSAuto] = lWSAuto
    rs_HCS![WellSequence] = WellID
    rs_HCS.Update
    
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid1.ApproxCount = MaxRow1
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.GetNewBookmark1:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent "Error " & Err.Number & " from frmWLSamples.GetNewBookmark1:  " & Err.Description
    Resume exit_function
      
End Function
Private Function StoreUserData1(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim Index As Long
    
' Figure out which row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow1 Or Col < 0 Or _
       Col >= MaxCol1 Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData1 = False
    Else
       
       rs_HCS.AbsolutePosition = Index
       rs_HCS.Edit
     
       Select Case Col
            Case 0
              rs_HCS![Sample Type] = Userval
            Case 1
              rs_HCS![SampleNo] = Userval
            Case 2
              rs_HCS![volume] = Userval
            Case 3
              rs_HCS![pp] = Userval
            Case 4
              rs_HCS![api] = Userval
            Case 5
              rs_HCS![gor] = Userval
            Case 6
              rs_HCS![colour] = Userval
            Case 7
              rs_HCS![fluor] = Userval
            Case 8
              rs_HCS![cgr] = Userval
            Case 9
              rs_HCS![Comments] = Userval
            Case Else
            ' this should not have happened!
        End Select
    
        rs_HCS.Update
        StoreUserData1 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.StoreUserData1:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.StoreUserData1:  " & Err.Description
    Resume exit_function
      
End Function

Private Function DeleteRow2(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, Index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow2 Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow2 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow2 = MaxRow2 - 1
    
    rs_Gas.AbsolutePosition = Index
    rs_Gas.Delete
    DeleteRow2 = True
    
' Calibrate scroll bars based on new dataset size
    TDBGrid2.ApproxCount = MaxRow2
    
exit_function:
  Exit Function
  
err_handler:
  MsgBox "Please Contact Stenning Group.  Error " & Err.Number & " from form frmWLSamples.DeleteRow2: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from form frmWLSamples.DeleteRow2: " & Err.Description
  Resume exit_function
  
End Function
Private Function getuserdata2(Bookmark As Variant, Col As Integer) As Variant
    Dim Index As Long
    Dim bm As Variant
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)

    
    If Index < 0 Or Index >= MaxRow2 Or _
        Col < 0 Or Col >= MaxCol2 Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        getuserdata2 = Null
    Else
        On Error Resume Next
        bm = rs_Gas.Bookmark
        On Error GoTo err_handler
        
        rs_Gas.AbsolutePosition = Index
      
        Select Case Col
            Case 0
              getuserdata2 = IIf(IsNull(rs_Gas![Sample Type]), "", rs_Gas![Sample Type])
            Case 1
              getuserdata2 = IIf(IsNull(rs_Gas![SampleNo]), "", rs_Gas![SampleNo])
            Case 2
              getuserdata2 = IIf(IsNull(rs_Gas![vol]), "", rs_Gas![vol])
            Case 3
              getuserdata2 = IIf(IsNull(rs_Gas![density]), "", rs_Gas![density])
            Case 4
              getuserdata2 = IIf(IsNull(rs_Gas![c1]), "", rs_Gas![c1])
            Case 5
              getuserdata2 = IIf(IsNull(rs_Gas![c2]), "", rs_Gas![c2])
            Case 6
              getuserdata2 = IIf(IsNull(rs_Gas![c3]), "", rs_Gas![c3])
            Case 7
              getuserdata2 = IIf(IsNull(rs_Gas![ic4]), "", rs_Gas![ic4])
            Case 8
              getuserdata2 = IIf(IsNull(rs_Gas![nc4]), "", rs_Gas![nc4])
            Case 9
              getuserdata2 = IIf(IsNull(rs_Gas![ic5]), "", rs_Gas![ic5])
            Case 10
              getuserdata2 = IIf(IsNull(rs_Gas![nc5]), "", rs_Gas![nc5])
            Case 11
              getuserdata2 = IIf(IsNull(rs_Gas![c6+]), "", rs_Gas![c6+])
            Case 12
              getuserdata2 = IIf(IsNull(rs_Gas![co2]), "", rs_Gas![co2])
            Case 13
              getuserdata2 = IIf(IsNull(rs_Gas![h2s]), "", rs_Gas![h2s])
            Case 14
              getuserdata2 = IIf(IsNull(rs_Gas![Comments]), "", rs_Gas![Comments])
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Gas.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
  If Err.Number = 3265 Then
    MsgBox "Error " & Err.Number & " from frmWLSamples.getuserdata2:  " & Err.Description & "Grid column " & Col, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata2:  " & Err.Description & "Grid column " & Col
  Else
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.getuserdata2:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata2:  " & Err.Description
  End If
  Resume exit_function
  
End Function
Private Function GetNewBookmark2() As Variant

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark2 = MakeBookmark(MaxRow2 + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow2 = MaxRow2 + 1
    
    
' Add a new row to the dataset
    rs_Gas.AddNew
    rs_Gas![WSAuto] = lWSAuto
    rs_Gas![WellSequence] = WellID
    rs_Gas.Update
    
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid2.ApproxCount = MaxRow2
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.GetNewBookmark2:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent "Error " & Err.Number & " from frmWLSamples.GetNewBookmark2:  " & Err.Description
    Resume exit_function
      
End Function
Private Function StoreUserData2(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim Index As Long
    
' Figure out which row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow2 Or Col < 0 Or _
       Col >= MaxCol2 Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData2 = False
    Else
       
       rs_Gas.AbsolutePosition = Index
       rs_Gas.Edit
     
       Select Case Col
            Case 0
              rs_Gas![Sample Type] = Userval
            Case 1
              rs_Gas![SampleNo] = Userval
            Case 2
              rs_Gas![vol] = Userval
            Case 3
              rs_Gas![density] = Userval
            Case 4
              rs_Gas![c1] = Userval
            Case 5
              rs_Gas![c2] = Userval
            Case 6
              rs_Gas![c3] = Userval
            Case 7
              rs_Gas![ic4] = Userval
            Case 8
              rs_Gas![nc4] = Userval
            Case 9
              rs_Gas![ic5] = Userval
             Case 10
              rs_Gas![nc5] = Userval
            Case 11
              rs_Gas![c6+] = Userval
            Case 12
              rs_Gas![co2] = Userval
            Case 13
              rs_Gas![h2s] = Userval
            Case 14
              rs_Gas![Comments] = Userval
            Case Else
            ' this should not have happened!
        End Select
    
        rs_Gas.Update
        StoreUserData2 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.StoreUserData2:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.StoreUserData2:  " & Err.Description
    Resume exit_function
      
End Function
Private Function DeleteRow3(Bookmark As Variant) As Boolean
' DeleteRow is called to logically delete a record
' (row) from the array.  The row to be deleted is
' given by the Bookmark parameter.

On Error GoTo err_handler

    Dim i As Long, Index As Long
    Dim j As Integer

' Figure out which row index the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow3 Then
        ' Row index is invalid, so exit the delete,
        ' indicating failure.
        DeleteRow3 = False
        Exit Function
    End If
    
' Decrement the number of rows in the dataset
    MaxRow3 = MaxRow3 - 1
    
    rs_Water.AbsolutePosition = Index
    rs_Water.Delete
    DeleteRow3 = True
    
' Calibrate scroll bars based on new dataset size
    TDBGrid3.ApproxCount = MaxRow2
    
exit_function:
  Exit Function
  
err_handler:
  MsgBox "Please Contact Stenning Group.  Error " & Err.Number & " from form frmWLSamples.DeleteRow3: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from form frmWLSamples.DeleteRow3: " & Err.Description
  Resume exit_function
  
End Function
Private Function getuserdata3(Bookmark As Variant, Col As Integer) As Variant
    Dim Index As Long
    Dim bm As Variant
    
    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)

    
    If Index < 0 Or Index >= MaxRow3 Or _
        Col < 0 Or Col >= MaxCol3 Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        getuserdata3 = Null
    Else
        On Error Resume Next
        bm = rs_Water.Bookmark
        On Error GoTo err_handler
        
        rs_Water.AbsolutePosition = Index
      
        Select Case Col
            Case 0
              getuserdata3 = IIf(IsNull(rs_Water![Sample Type]), "", rs_Water![Sample Type])
            Case 1
              getuserdata3 = IIf(IsNull(rs_Water![SampleNo]), "", rs_Water![SampleNo])
            Case 2
              getuserdata3 = IIf(IsNull(rs_Water![vol]), "", rs_Water![vol])
            Case 3
              getuserdata3 = IIf(IsNull(rs_Water![density]), "", rs_Water![density])
            Case 4
              getuserdata3 = IIf(IsNull(rs_Water![colour]), "", rs_Water![colour])
            Case 5
              getuserdata3 = IIf(IsNull(rs_Water![fluor]), "", rs_Water![fluor])
            Case 6
              getuserdata3 = IIf(IsNull(rs_Water![NO3]), "", rs_Water![NO3])
            Case 7
              getuserdata3 = IIf(IsNull(rs_Water![pH]), "", rs_Water![pH])
            Case 8
              getuserdata3 = IIf(IsNull(rs_Water![Cl]), "", rs_Water![Cl])
            Case 9
              getuserdata3 = IIf(IsNull(rs_Water![K]), "", rs_Water![K])
            Case 10
              getuserdata3 = IIf(IsNull(rs_Water![tracer]), "", rs_Water![tracer])
            Case 11
              getuserdata3 = IIf(IsNull(rs_Water![Rw]), "", rs_Water![Rw])
            Case 12
              getuserdata3 = IIf(IsNull(rs_Water![RwTemp]), "", rs_Water![RwTemp])
            Case 13
              getuserdata3 = IIf(IsNull(rs_Water![Comments]), "", rs_Water![Comments])
            Case Else
              'this should not have happened!
        End Select
        
        On Error Resume Next
        rs_Water.Bookmark = bm
        
    End If
    
exit_function:
  Exit Function
  
err_handler:
  If Err.Number = 3265 Then
    MsgBox "Error " & Err.Number & " from frmWLSamples.getuserdata3:  " & Err.Description & "Grid column " & Col, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata3:  " & Err.Description & "Grid column " & Col
  Else
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.getuserdata3:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.getuserdata3:  " & Err.Description
  End If
  
  Resume exit_function
  
End Function
Private Function GetNewBookmark3() As Variant

' GetNewBookmark is called when we need to create a
' bookmark for a newly added record (row), in tdbgrid.

    On Error GoTo err_handler

' Since the grid row index of the last record is
' (MaxRow), the next available index for the row
' to be added is (MaxRow+1), so create a bookmark for
' the new row using MaxRow as an index.
    GetNewBookmark3 = MakeBookmark(MaxRow3 + abs_Start)
    
    
' Increment the number of rows in our dataset
    MaxRow3 = MaxRow3 + 1
    
    
' Add a new row to the dataset
    rs_Water.AddNew
    rs_Water![WSAuto] = lWSAuto
    rs_Water![WellSequence] = WellID
    rs_Water.Update
    
'
' Calibrate the scroll bars based on the new dataset
' size.
    TDBGrid3.ApproxCount = MaxRow3
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.GetNewBookmark3:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent "Error " & Err.Number & " from frmWLSamples.GetNewBookmark3:  " & Err.Description
    Resume exit_function
      
End Function
Private Function StoreUserData3(Bookmark As Variant, _
        Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

    On Error GoTo err_handler
    
    Dim Index As Long
    
' Figure out which row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, abs_Start)
    
    If Index < 0 Or Index >= MaxRow3 Or Col < 0 Or _
       Col >= MaxCol3 Then
     ' Cell position is invalid, so just return null
     ' to indicate failure
       StoreUserData3 = False
    Else
       
       rs_Water.AbsolutePosition = Index
       rs_Water.Edit
     
       Select Case Col
            Case 0
              rs_Water![Sample Type] = Userval
            Case 1
              rs_Water![SampleNo] = Userval
            Case 2
              rs_Water![vol] = Userval
            Case 3
              rs_Water![density] = Userval
            Case 4
              rs_Water![colour] = Userval
            Case 5
              rs_Water![fluor] = Userval
            Case 6
              rs_Water![NO3] = Userval
            Case 7
              rs_Water![pH] = Userval
            Case 8
              rs_Water![Cl] = Userval
            Case 9
              rs_Water![K] = Userval
             Case 10
              rs_Water![tracer] = Userval
            Case 11
              rs_Water![Rw] = Userval
            Case 12
              rs_Water![RwTemp] = Userval
            Case 13
              rs_Water![Comments] = Userval
            Case Else
            ' this should not have happened!
        End Select
    
        rs_Water.Update
        StoreUserData3 = True
       
    End If
    
exit_function:
    Exit Function
  
err_handler:
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.StoreUserData3:  " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLSamples.StoreUserData3:  " & Err.Description
    Resume exit_function
      
End Function
Private Sub UpdateSamples()
On Error GoTo err_handler

  rs_Samples.Edit
  
  If Not IsNull(dtpSDate.Value) Then rs_Samples![SampleDate] = dtpSDate
  If IsNumeric(Text2(0)) Then rs_Samples![ChamberPressurepsig] = Text2(0)
  If Len(Text2(1)) > 0 Then rs_Samples![SampleNumber] = Text2(1)
  If Len(Text2(2)) > 0 Then rs_Samples![ChamberNumber] = Text2(2)
  If Len(Text2(3)) > 0 Then rs_Samples![ChamberSize] = Text2(3)
  If Len(Text2(4)) > 0 Then rs_Samples![Comments] = Text2(4)
  If cboSampleType.ListIndex >= 0 Then rs_Samples![SampleType] = cboSampleType
    
  rs_Samples.Update
    

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.UpdateSamples:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.UpdateSamples:  " & Err.Description
  Resume exit_sub
       
End Sub

Private Sub btnAdd_Click()
On Error GoTo err_handler

  Dim i As Integer
  
' update any edits to existing record
  UpdateSamples

  rs_Samples.AddNew
  rs_Samples![WPDAuto] = lWPDAuto
  rs_Samples![WellSequence] = WellID
  rs_Samples.Update
  rs_Samples.Bookmark = rs_Samples.LastModified

  dtpSDate = Date

  For i = 0 To 3
    Text2(i).Text = ""
  Next i

  cboSampleType.ListIndex = -1
  dtpSDate.SetFocus
  
  SetupGrids

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.btnAdd_Click:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.btnAdd_Click:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub btnClose_Click()
  UpdateSamples
  Unload Me
End Sub


Private Sub btnDelete_Click()
On Error GoTo err_handler

  Dim i As Integer
  
  If Not rs_Samples.EOF Then
    i = MsgBox("Delete Current Record?", vbYesNo + vbQuestion, "Delete Record")
    If i = vbYes Then
        rs_Samples.Delete
        i = MsgBox("Record deleted.  Form will close", vbOKOnly, "Exit/Add Record")
        Unload Me
    End If
  End If

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.btnDelete_Click:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.btnDelete_Click:  " & Err.Description
  Resume exit_sub
      
End Sub




Private Sub Form_Load()
On Error GoTo err_handler

  Dim Item As TrueDBGrid80.ValueItem
  Dim rs_SType As dao.Recordset
  Dim sSQL As String
  Dim MaxOfSTCode As Long
  
  dtpSDate.CustomFormat = "dd-MMM-yyyy"
  dtpSDate.Format = dtpCustom
  
  Set db = OpenDatabase(sDBPathName)
  
  sSQL = "SELECT tblWLSTCodes.*, *" _
    & " From tblWLSTCodes " _
    & " ORDER BY tblWLSTCodes.STCodeType, tblWLSTCodes.STCode"
    
  Set rs_SType = db.OpenRecordset(sSQL, dbOpenForwardOnly)
  
  cboSampleType.Clear
  TDBGrid1.Columns("Sample Type").ValueItems.Clear
  TDBGrid2.Columns("Sample Type").ValueItems.Clear
  TDBGrid3.Columns("Sample Type").ValueItems.Clear
  
  Set Item = New TrueDBGrid80.ValueItem
  
  Do While Not rs_SType.EOF
    
    Item.Value = rs_SType.Fields("STCode").Value
    Item.DisplayValue = rs_SType.Fields("STDesc").Value
    
    Select Case rs_SType.Fields("STCodeType").Value
      Case 0
        cboSampleType.AddItem Item.DisplayValue
      Case 1
        TDBGrid1.Columns("Sample Type").ValueItems.Add Item
      Case 2
        TDBGrid2.Columns("Sample Type").ValueItems.Add Item
      Case 3
        TDBGrid3.Columns("Sample Type").ValueItems.Add Item
    End Select
        
    rs_SType.MoveNext
    
  Loop
  
' ### patch to get sample header sample types from tblWLSTCodes
' ### instead of Sample table, as in previous version
  If cboSampleType.ListCount = 0 Then
  ' find highest STCode
    sSQL = "Select Max(STCode) as MaxOfSTCode from tblWLSTCodes"
    Set rs_SType = db.OpenRecordset(sSQL, dbOpenForwardOnly)
    If rs_SType.EOF Then
      MaxOfSTCode = 0
    Else
      MaxOfSTCode = rs_SType![MaxOfSTCode]
    End If
    
    sSQL = "insert into tblWLSTCodes (STCode, STCodeType, STDesc) Values (" _
      & Trim(Str(MaxOfSTCode + 1)) & ", 0, 'Dump Chamber')"
    DBEngine.BeginTrans
    db.Execute sSQL
    sSQL = "insert into tblWLSTCodes (STCode, STCodeType, STDesc) Values (" _
      & Trim(Str(MaxOfSTCode + 2)) & ", 0, 'Segregated PVT')"
    db.Execute sSQL
    DBEngine.CommitTrans
   
    cboSampleType.AddItem "Dump Chamber"
    cboSampleType.AddItem "Segregated PVT"
  End If
' ###
' ### end of patch
  
   
' rs_SType.Close
  Set rs_SType = Nothing

' Initialise datasources
  lWPDAuto = frmWLPressureData.lWPDAuto
  
  sSQL = "SELECT * From [Wireline Sample Table]" _
    & " WHERE ((([Wireline Sample Table].WPDAuto)= " & lWPDAuto & ")" _
    & " AND (([Wireline Sample Table].WellSequence)= " & WellID & "))"
  
  Set rs_Samples = db.OpenRecordset(sSQL, dbOpenDynaset)
  
  On Error Resume Next
  rs_Samples.MoveLast
  On Error GoTo err_handler
  
  If rs_Samples.EOF Then
     rs_Samples.AddNew
     rs_Samples.Fields![WPDAuto] = lWPDAuto
     rs_Samples![WellSequence] = WellID
     rs_Samples.Update
     rs_Samples.Bookmark = rs_Samples.LastModified
  End If
 
 
  SetupFields  'populate Sample header fields
  
  SetupGrids   'populate Sample data grids
  
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLsamples.Form_Load: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmWLsamples.Form_Load: " & Err.Description
  Resume exit_sub

End Sub




Private Sub Form_Unload(Cancel As Integer)
  
  rs_Samples.Close
  Set rs_Samples = Nothing
  rs_HCS.Close
  Set rs_HCS = Nothing
  rs_Gas.Close
  Set rs_Gas = Nothing
  rs_Water.Close
  Set rs_Water = Nothing
  db.Close
  Set db = Nothing
 
End Sub




Private Sub TDBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  Select Case ColIndex
    Case 2, 3, 4, 5, 8
        If Not IsValidDouble(TDBGrid1.Text) Then
            TDBGrid1.PostMsg 1
            Cancel = True
        End If
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_BeforeColUpdate:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_BeforeColUpdate:  " & Err.Description
  Resume exit_sub
        
End Sub



Private Sub TDBGrid1_LostFocus()
On Error GoTo err_handler

  If TDBGrid1.DataChanged Then
    TDBGrid1.Update
  End If
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_LostFocus:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_LostFocus:  " & Err.Description
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_PostEvent(ByVal MsgId As Integer)
On Error GoTo err_handler

    If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_LostFocus:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_LostFocus:  " & Err.Description
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid1.GetBookmark(0), abs_Start)
  If rpos >= abs_Start And MaxRow1 > 0 Then _
    rs_HCS.AbsolutePosition = IndexFromBookmark(TDBGrid1.GetBookmark(0), abs_Start)
    
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_RowColChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_RowColChange:  " & Err.Description
  Resume exit_sub
        
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid1.SetFocus
  rpos = IndexFromBookmark(rs_HCS.GetBookmark(0), abs_Start)
    
  If rpos >= abs_Start And MaxRow1 > 0 Then _
    rs_HCS.AbsolutePosition = IndexFromBookmark(TDBGrid1.GetBookmark(0), abs_Start)
     
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_SelChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_SelChange:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, non_null As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark1()

' Loop over all the columns of the row, storing
' non-Null values
    non_null = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.Value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid1.Columns(i).DefaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData1(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow1 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
          non_null = non_null + 1
       End If
    Next i
    If non_null = 0 Then
      DeleteRow1 NewRowBookmark
      RowBuf.RowCount = 0
    End If

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_UnboundAddData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLPressureData.tdbgrid1_UnboundAddData:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow1(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub TDBGrid1_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal offset As Long, ApproximatePosition As Long)
  Dim ColIndex As Integer, j As Integer
  Dim RowsFetched As Integer, i As Long
  Dim NewPosition As Long, Bookmark As Variant

  On Error GoTo err_handler

  RowsFetched = 0
    
  For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   offset + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = getuserdata1(Bookmark, _
                                 ColIndex)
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
  NewPosition = IndexFromBookmark(StartLocation, offset)
  If NewPosition >= 0 Then _
       ApproximatePosition = NewPosition
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_unboundReadDataEx:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_UnboundReadDataEx:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid1_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData1(WriteLocation, i, _
               RowBuf.Value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            End If                  ' exit the event.
        End If
    Next i
    

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid1_UnboundWriteData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid1_UnboundWriteData:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  Select Case ColIndex
    Case 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13
        If Not IsValidDouble(TDBGrid2.Text) Then
            TDBGrid2.PostMsg 1
            Cancel = True
        End If
  End Select

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_BeforeColUpdate:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_BeforeColUpdate:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_LostFocus()
On Error GoTo err_handler

  If TDBGrid2.DataChanged Then
    TDBGrid2.Update
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_LostFocus:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_LostFocus:  " & Err.Description
  Resume exit_sub
      
End Sub


Private Sub TDBGrid2_PostEvent(ByVal MsgId As Integer)
On Error GoTo err_handler

  If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_PostEvent:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_PostEvent:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub TDBGrid2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid2.GetBookmark(0), abs_Start)
  If rpos >= abs_Start And MaxRow2 > 0 Then _
    rs_Gas.AbsolutePosition = IndexFromBookmark(TDBGrid2.GetBookmark(0), abs_Start)
    
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_RowColChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_RowColChange:  " & Err.Description
  Resume exit_sub
        
End Sub

Private Sub TDBGrid2_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid2.SetFocus
  rpos = IndexFromBookmark(rs_Gas.GetBookmark(0), abs_Start)
    
  If rpos >= abs_Start And MaxRow2 > 0 Then _
    rs_Gas.AbsolutePosition = IndexFromBookmark(TDBGrid2.GetBookmark(0), abs_Start)
     
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_SelChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_SelChange:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, non_null As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark2()

' Loop over all the columns of the row, storing
' non-Null values
    non_null = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.Value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid2.Columns(i).DefaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData2(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow2 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
          non_null = non_null + 1
       End If
    Next i
    If non_null = 0 Then
      DeleteRow2 NewRowBookmark
      RowBuf.RowCount = 0
    End If

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_UnboundAddData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLPressureData.tdbgrid2_UnboundAddData:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow2(Bookmark) Then Bookmark = Null
    
End Sub

Private Sub TDBGrid2_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal offset As Long, ApproximatePosition As Long)
  Dim ColIndex As Integer, j As Integer
  Dim RowsFetched As Integer, i As Long
  Dim NewPosition As Long, Bookmark As Variant

  On Error GoTo err_handler

  RowsFetched = 0
    
  For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   offset + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = getuserdata2(Bookmark, _
                                 ColIndex)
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
  NewPosition = IndexFromBookmark(StartLocation, offset)
  If NewPosition >= 0 Then _
       ApproximatePosition = NewPosition
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_unboundReadDataEx:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_UnboundReadDataEx:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid2_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData2(WriteLocation, i, _
               RowBuf.Value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            End If                  ' exit the event.
        End If
    Next i
    

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid2_UnboundWriteData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_UnboundWriteData:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub TDBGrid3_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
On Error GoTo err_handler

  Select Case ColIndex
    Case 2, 3, 6, 7, 8, 9, 11, 12
        If Not IsValidDouble(TDBGrid3.Text) Then
            TDBGrid3.PostMsg 1
            Cancel = True
        End If
  End Select
 
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_BeforeColUpdate:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid2_BeforeColUpdate:  " & Err.Description
  Resume exit_sub
      
End Sub

Private Sub TDBGrid3_LostFocus()
On Error GoTo err_handler

  If TDBGrid3.DataChanged Then
    TDBGrid3.Update
  End If
  
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_LostFocus:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid3_LostFocus:  " & Err.Description
  Resume exit_sub
      
End Sub


Private Sub TDBGrid3_PostEvent(ByVal MsgId As Integer)
On Error GoTo Errorh
If MsgId = 1 Then MsgBox "Enter Numeric Data only in this cell"
Exit Sub
Errorh:
MsgBox "An error has occured" & vbLf & vbCr & "Error #: " & Err.Number _
& vbLf & vbCr & Err.Description, vbOKOnly + vbCritical, "Error"
End Sub

Private Sub TDBGrid3_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo err_handler

  Dim rpos As Long
  
  rpos = IndexFromBookmark(TDBGrid3.GetBookmark(0), abs_Start)
  If rpos >= abs_Start And MaxRow3 > 0 Then _
    rs_Water.AbsolutePosition = IndexFromBookmark(TDBGrid3.GetBookmark(0), abs_Start)
    
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_RowColChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid3_RowColChange:  " & Err.Description
  Resume exit_sub
        
End Sub

Private Sub TDBGrid3_SelChange(Cancel As Integer)
  Dim rpos As Long
    
  On Error GoTo err_handler
    
  TDBGrid3.SetFocus
  rpos = IndexFromBookmark(rs_Water.GetBookmark(0), abs_Start)
    
  If rpos >= abs_Start And MaxRow3 > 0 Then _
    rs_Water.AbsolutePosition = IndexFromBookmark(TDBGrid3.GetBookmark(0), abs_Start)
     
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_SelChange:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid3_SelChange:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundAddData(ByVal RowBuf As TrueDBGrid80.RowBuffer, NewRowBookmark As Variant)
' UnboundAddData is fired when the user adds a new
' row of data to an unbound grid to alert your
' application that it must add a new row of data to
' its unbound dataset.  This event will NOT be fired
' if the grid's AllowAddNew property is set to False.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in an
' array or database.  The function returns True if the
' data is acceptable and can be stored, False otherwise.

' First, get a bookmark for the new row.  Do this with
' a function, GetNewBookmark.  This function allocates
' a new row of data in the storage medium (array or
' database), and returns a variant containing a
' bookmark for the added row.
        
    Dim NewVal As Variant
    Dim i As Integer, non_null As Integer
    
    On Error GoTo err_handler
    
' Create a new row in the array and get a bookmark for
' the new row
    NewRowBookmark = GetNewBookmark3()

' Loop over all the columns of the row, storing
' non-Null values
    non_null = 0
    For i = 0 To RowBuf.ColumnCount - 1
        ' Note that since only one row of data may be
        ' added at a time, the first index of the row
        ' buffer Value array is always 0.
       NewVal = RowBuf.Value(0, i)
       If IsNull(NewVal) Then
            ' The row buffer does not contain a value for
            ' this column.  A default value should be set.
            ' A convenient value is the default value for
            ' the column.
            NewVal = TDBGrid3.Columns(i).DefaultValue
       Else
    
      '   Now store the new values.
          If Not StoreUserData3(NewRowBookmark, i, NewVal) Then
            ' Storage of the data has failed.  Delete the
            ' added row using a function, DeleteRow, which
            ' takes a bookmark as an argument.  Also,
            ' indicate that the update has failed by setting
            ' RowCount to 0.
            DeleteRow3 NewRowBookmark
            RowBuf.RowCount = 0
            Exit Sub          ' It failed, so exit the event.
          End If
          non_null = non_null + 1
       End If
    Next i
    If non_null = 0 Then
      DeleteRow3 NewRowBookmark
      RowBuf.RowCount = 0
    End If

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_UnboundAddData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLPressureData.tdbgrid3_UnboundAddData:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundDeleteRow(Bookmark As Variant)
' UnboundDeleteRow is fired when the user deletes an
' existing row in the Unbound grid.  This event alerts
' the user that the program must delete the row
' specified by the Bookmark parameter from the dataset.
' Here, an auxiliary function (DeleteRow) is used to do
' this.

    If Not DeleteRow3(Bookmark) Then Bookmark = Null
      
End Sub

Private Sub TDBGrid3_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal offset As Long, ApproximatePosition As Long)
  Dim ColIndex As Integer, j As Integer
  Dim RowsFetched As Integer, i As Long
  Dim NewPosition As Long, Bookmark As Variant

  On Error GoTo err_handler

  RowsFetched = 0
    
  For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   offset + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer
        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = getuserdata3(Bookmark, _
                                 ColIndex)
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
  NewPosition = IndexFromBookmark(StartLocation, offset)
  If NewPosition >= 0 Then _
       ApproximatePosition = NewPosition
       
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_unboundReadDataEx:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid3_UnboundReadDataEx:  " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub TDBGrid3_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
' UnboundWriteData event is fired when the user
' modifies an existing row within an unbound grid and
' attempts to commit the changes by moving to another
' row or calling the Update method of the grid.  This
' notifies the program that data has changed in the
' grid and it needs to be stored in the data source.

' RowBuf is the row buffer from which you retrieve the
' data to be stored in the data source.  Since only
' one row can be updated at a time, RowBuf.RowCount
' always equals 1.  If a particular column in the row
' has not been changed, its element in the RowBuf.Value
' array will be null.

' WriteLocation is a bookmark that identifies the row
' to be updated.

' Assume that a function StoreUserData(bookmark, col,
' value) takes a row bookmark, a column index, and a
' variant with the appropriate data to be stored in
' an array or database.  The function returns True if
' the data is acceptable and can be stored, False
' otherwise.
    
    Dim i As Integer
    
    On Error GoTo err_handler
    
' Loop over all the columns of the row, storing
' non-Null values
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.Value(0, i)) Then
            If Not StoreUserData3(WriteLocation, i, _
               RowBuf.Value(0, i)) Then
               RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            End If                  ' exit the event.
        End If
    Next i
    

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmWLSamples.tdbgrid3_UnboundWriteData:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent "Error " & Err.Number & " from frmWLSamples.tdbgrid3_UnboundWriteData:  " & Err.Description
  Resume exit_sub
      
End Sub




Private Sub Text2_KeyPress(Index As Integer, KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      '
  End Select
End Sub

Private Sub Text2_Validate(Index As Integer, Cancel As Boolean)

If Index <> 0 Then Exit Sub

  If Not IsValidDouble(Text2(0)) Then
    If MsgBox("Data must be numeric", vbOKCancel, "Input Error") = vbOK Then
      Call MoveToTextBox(Text2(0))
      Cancel = True
    Else
      Text2(0) = IIf(IsNull(rs_Samples![ChamberPressurepsig]), "", rs_Samples![ChamberPressurepsig])
      Cancel = False
    End If
  End If

End Sub
