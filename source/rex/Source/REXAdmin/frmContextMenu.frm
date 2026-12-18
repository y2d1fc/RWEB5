VERSION 5.00
Begin VB.Form frmContextMenu 
   Caption         =   "Form1"
   ClientHeight    =   1050
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   1680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1050
   ScaleWidth      =   1680
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuAction 
      Caption         =   "Context Menu"
      Begin VB.Menu mnuActionSubMenu 
         Caption         =   "&New"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmContextMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvarCommand As Object

Public Sub Init(ByRef Command As Object)
    
    Set mvarCommand = Command
        
End Sub

Private Sub Form_Load()
            
    ConstructMenu
                
End Sub

Private Sub ConstructMenu()

    Dim CommandCaption() As String
    Dim CommandName() As String
    
    CommandCaption = mvarCommand.GetAvailableCommandCaption
    CommandName = mvarCommand.GetAvailableCommandName
    
    Dim intMax As Integer
    intMax = UBound(CommandName)
    
    Dim i As Integer
    For i = 0 To intMax
        If i > 0 Then
            Load mnuActionSubMenu(i)
        End If
        
        With mnuActionSubMenu(i)
            .Visible = True
            .Caption = CommandCaption(i)
            .Tag = CommandName(i)
        End With
    Next i
    
End Sub

Private Sub mnuActionSubMenu_Click(Index As Integer)
    
    On Error GoTo ErrorHandler
    
    CallByName mvarCommand, mnuActionSubMenu(Index).Tag, VbMethod
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub
