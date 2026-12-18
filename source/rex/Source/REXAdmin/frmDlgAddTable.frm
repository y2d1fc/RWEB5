VERSION 5.00
Begin VB.Form frmDlgAddTable 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Table"
   ClientHeight    =   5025
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5025
   Icon            =   "frmDlgAddTable.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstTable 
      Height          =   4350
      Left            =   60
      MultiSelect     =   1  'Simple
      TabIndex        =   2
      Top             =   60
      Width           =   4875
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   3750
      TabIndex        =   1
      Top             =   4560
      Width           =   1185
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Add"
      Height          =   345
      Left            =   2460
      TabIndex        =   0
      Top             =   4560
      Width           =   1185
   End
End
Attribute VB_Name = "frmDlgAddTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvarIsCancel As Boolean
Private adrTables As ADODB.Recordset
Private mvarAllTables As Collection
Private mvarSelectedTables As Collection
Private mvarAllLinks As Collection
Private mvarTables As Collection

Public Sub Init(ByRef AllTables As Collection, ByRef SelectedTables As Collection, ByRef AllLinks As Collection)
    
    Set mvarAllTables = AllTables
    Set mvarSelectedTables = SelectedTables
    Set mvarAllLinks = AllLinks
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Get SelectedTables() As Collection
    Set SelectedTables = mvarTables
End Property

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    Set mvarTables = New Collection
    
    Dim i As Integer, intMax As Integer
    intMax = lstTable.ListCount - 1
    For i = 0 To intMax
        If lstTable.Selected(i) Then
            mvarTables.Add mvarAllTables(lstTable.List(i)), mvarAllTables(lstTable.List(i)).TableAlias
        End If
    Next i

    mvarIsCancel = False
    Unload Me
    
End Sub

Private Sub Form_Load()
            
    mvarIsCancel = True
    If mvarSelectedTables.Count > 0 Then
        Dim objRelatedTables As Collection
        Set objRelatedTables = GetConnectedTables()
        CollectionOfTableToListBox objRelatedTables, lstTable
    Else
        CollectionOfTableToListBox mvarAllTables, lstTable
    End If
    
End Sub

Private Function GetConnectedTables() As Collection
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim objTable As ViewTable
    For Each objTable In mvarAllTables
        If Not IsTableSelected(objTable) Then
            If IsTableConnected(objTable) Then
                objTables.Add objTable, objTable.TableAlias
            End If
        End If
    Next objTable
    
    Set GetConnectedTables = objTables
    
End Function

Private Function IsTableSelected(ByRef Table As ViewTable) As Boolean
    
    Dim i As Integer, intMax As Integer
    intMax = mvarSelectedTables.Count
    For i = 1 To intMax
        If mvarSelectedTables(i).TableAlias = Table.TableAlias Then
            Exit For
        End If
    Next i
    
    IsTableSelected = (i <= intMax)
    
End Function

Private Function IsTableConnected(ByRef Table As ViewTable) As Boolean
    
    Dim i As Integer, intMax As Integer, objTable As ViewTable, objLink As ViewTableLink
    intMax = mvarSelectedTables.Count
    For i = 1 To intMax
        Set objTable = mvarSelectedTables(i)
        For Each objLink In mvarAllLinks
            If objLink.PrimaryTable.TableAlias = objTable.TableAlias Then
                If objLink.ForeignTable.TableAlias = Table.TableAlias Then
                    IsTableConnected = True
                    Exit Function
                End If
            ElseIf objLink.ForeignTable.TableAlias = objTable.TableAlias Then
                If objLink.PrimaryTable.TableAlias = Table.TableAlias Then
                    IsTableConnected = True
                    Exit Function
                End If
            End If
        Next objLink
    Next i
    
    'IsTableConnected = (i <= intMax)
    
End Function
