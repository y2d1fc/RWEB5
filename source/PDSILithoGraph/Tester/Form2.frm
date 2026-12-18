VERSION 5.00
Begin VB.Form Form2 
   Caption         =   "Form2"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8595
   LinkTopic       =   "Form2"
   ScaleHeight     =   6195
   ScaleWidth      =   8595
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command7 
      Caption         =   "LaVolpe Tile"
      Height          =   435
      Left            =   6930
      TabIndex        =   9
      Top             =   2880
      Width           =   1440
   End
   Begin VB.PictureBox Picture2 
      AutoRedraw      =   -1  'True
      Height          =   2850
      Left            =   540
      ScaleHeight     =   186
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   396
      TabIndex        =   8
      Top             =   2835
      Width           =   6000
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Save Litho Image to File"
      Height          =   435
      Left            =   5640
      TabIndex        =   7
      Top             =   2250
      Width           =   2295
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Load another dictionary file"
      Height          =   495
      Left            =   225
      TabIndex        =   6
      Top             =   1275
      Width           =   3255
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Edit Dictionary"
      Height          =   465
      Left            =   225
      TabIndex        =   5
      Top             =   1860
      Width           =   3240
   End
   Begin VB.TextBox Text1 
      Height          =   405
      Left            =   4545
      TabIndex        =   4
      Text            =   "522"
      Top             =   1770
      Width           =   1020
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Show Litho Image"
      Height          =   450
      Left            =   5670
      TabIndex        =   3
      Top             =   1755
      Width           =   2235
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   705
      Left            =   4455
      ScaleHeight     =   705
      ScaleWidth      =   1935
      TabIndex        =   2
      Top             =   165
      Width           =   1935
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Load default.ltd"
      Height          =   495
      Left            =   195
      TabIndex        =   1
      Top             =   720
      Width           =   3255
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Import From Folder: .\Images"
      Height          =   495
      Left            =   180
      TabIndex        =   0
      Top             =   165
      Width           =   3285
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim sFolder As String
Dim fso As FileSystemObject
Dim dict As New LithoDictionary
Dim sConn As String

Private Sub Command1_Click()
    
    dict.ConnectionString = sConn
    If dict.LoadFromFolder(sFolder) Then
    End If
    
    'dict.Save sFolder & "\default.ltd"
    
End Sub

Private Sub Command2_Click()
    dict.ConnectionString = sConn
    'dict.LoadFromFile sFolder & "\default.ltd"
    dict.LoadFromFile "C:\SVN RWEB\PDSILithoGraph\standard.ltd"
    MsgBox "Load completed"
End Sub

Private Sub Command3_Click()
    If dict.Items.RecordCount > 0 Then
        Dim lg As New LithoGraph
        Dim data() As Byte
        On Error GoTo errhandler
        
        If Not IsNumeric(Trim(Text1.Text)) Then
            Exit Sub
        End If
        
        data = dict.GetItem(CInt(Trim(Text1.Text))).Image
        
        If lg.LoadImageFromStream(data) Then
            Picture1.Cls
            'lg.Fill Picture1, 0, 0, Picture1.Width, Picture1.Height
            
            Picture1.Height = Picture1.ScaleY(lg.GetHeight, vbPixels, Picture1.ScaleMode)
            Picture1.Width = Picture1.ScaleX(lg.GetWidth, vbPixels, Picture1.ScaleMode)
            
            lg.Draw Picture1, False, False
            Set Picture1.Picture = Picture1.Image
            Picture1.Refresh
            
            
        End If
        
    End If
    Exit Sub
errhandler:
    MsgBox "No image for requested code"
End Sub

Private Sub Command4_Click()
    dict.Edit
End Sub

Private Sub Command5_Click()
    dict.ConnectionString = sConn
    dict.LoadFromFile sFolder & "\default_corrupted.ltd"  '"\arnold1.ltd"
    
    MsgBox "Load completed"
End Sub

Private Sub Command6_Click()
    dict.SaveLithoImageToFile 522, "C:\tmp522.png"
End Sub

'Private Sub Command7_Click()
'Dim lg As New LithoGraph
'   lg.TilesImageDIB Picture1, Picture2, 100, 5
'End Sub

Private Sub Form_Load()
    sFolder = App.Path & "\Images"
    sConn = "Provider=sqloledb;data source=arnold-pc\sql2008;initial catalog=ftirnov;user id=rweb_login;password=power"
    Set fso = New FileSystemObject
End Sub


