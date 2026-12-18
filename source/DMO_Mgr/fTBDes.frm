VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form fTBDes 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Table Design"
   ClientHeight    =   4395
   ClientLeft      =   60
   ClientTop       =   300
   ClientWidth     =   6270
   Icon            =   "fTBDes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4395
   ScaleWidth      =   6270
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "&Permissions"
      Height          =   360
      Index           =   4
      Left            =   4985
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1215
   End
   Begin VB.ComboBox cbo 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Trigger"
      Height          =   360
      Index           =   3
      Left            =   3765
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Indexes"
      Height          =   360
      Index           =   2
      Left            =   2555
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox tFlex 
      BackColor       =   &H8000000D&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   360
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Save"
      Height          =   360
      Index           =   1
      Left            =   1335
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Close"
      Height          =   360
      Index           =   0
      Left            =   120
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid Flex 
      Height          =   3735
      Left            =   0
      TabIndex        =   7
      Top             =   120
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   6588
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
   End
   Begin VB.Image img 
      Height          =   165
      Index           =   2
      Left            =   0
      Picture         =   "fTBDes.frx":000C
      Top             =   3840
      Visible         =   0   'False
      Width           =   165
   End
   Begin VB.Image img 
      Height          =   165
      Index           =   1
      Left            =   240
      Picture         =   "fTBDes.frx":00E6
      Top             =   0
      Visible         =   0   'False
      Width           =   165
   End
   Begin VB.Image img 
      Height          =   165
      Index           =   0
      Left            =   0
      Picture         =   "fTBDes.frx":01C0
      Top             =   0
      Visible         =   0   'False
      Width           =   165
   End
End
Attribute VB_Name = "fTBDes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private miRow As Integer        'Riga Flex
Private bAccept As Boolean
Private mbNewTbl As Boolean
Private sDBName As String
Private sStuff As String
Private Elem() As PageElement
Private iTmpType As iPropG
Private bDirty As Boolean
Private bEditable As Boolean
Private mbExit As Boolean
Private colTBBase As Collection
Private colTB As Collection
Private bLoading As Boolean
Private bAcceptSpace As Boolean
Private colComputed As Collection


Public Property Let DBName(ByVal sVal As String)
    sDBName = sVal
End Property
Public Property Let NewTbl(ByVal bVal As Boolean)
    mbNewTbl = bVal
End Property


Private Sub cbo_KeyDown(KeyCode As Integer, Shift As Integer)

    Dim iCode As Integer
    
    If Shift = 0 Then
        Select Case KeyCode
            Case vbKeyRight, vbKeyLeft
                iCode = KeyCode
                KeyCode = 0
                cbo.Visible = False
                Flex.Col = Flex.Col - (38 - iCode)
        End Select
    End If
End Sub

Private Sub cbo_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii
        Case vbKeyEscape
            KeyAscii = 0
            Flex.SetFocus
        Case vbKeyReturn
            KeyAscii = 0
            bAccept = True
            Flex.SetFocus
    End Select

End Sub

Private Sub cbo_LostFocus()
    
    Dim oType As SQLDMO.SystemDatatype
    Dim sBuf As String
    Dim bUDT As Boolean
    Dim iCol As Integer
    
    iCol = -1
    If bAccept Then
        bUDT = cbo.ItemData(cbo.ListIndex)
        Debug.Print colTB.Item(miRow).oType
        sBuf = cbo.List(cbo.ListIndex)
        iCol = Flex.Col
        With colTB.Item(miRow)
            .IsUDT() = bUDT
            If Not bUDT Then
                .UdtName() = ""
                .oType() = sBuf
                Set oType = objServer.Databases(sDBName).SystemDatatypes(sBuf)
                .oIdentity() = False 'oType.AllowIdentity
                .oIDInc() = 0
                .oIDInit() = 0
                If oType.IsNumeric Then
                    .oPrecision() = 18
                    .oScale() = 0
                End If
                If oType.AllowLength Then
                    .oSize() = 10
                Else
                    .oSize() = oType.MaximumLength
                End If
                
            Else
                .UdtName() = Trim$(Left$(sBuf, InStr(sBuf, "(") - 1))
                sBuf = Mid$(sBuf, InStr(sBuf, "(") + 1)
                sBuf = Left$(sBuf, Len(sBuf) - 1)
                .oType() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).BaseType
                .oNull() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).AllowNulls
                .oDefault() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).Default
                
                If objServer.Databases(sDBName).SystemDatatypes(objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).BaseType).IsNumeric Then
                    .oPrecision() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).NumericPrecision
                    .oScale() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).NumericScale
                End If
                .oSize() = objServer.Databases(sDBName).UserDefinedDatatypes(.UdtName()).MaxSize
            End If
            
            If .oStatus() <= Changed Then .oStatus() = Changed
            Debug.Print .oName()
            bDirty = True
            
            Flex.Col = 10
            Set Flex.CellPicture = img(Abs(.oIdentity())).Picture
            sBuf = .oType()
            If bUDT Then sBuf = .UdtName() & " (" & sBuf & ")"
                   
            Flex.TextMatrix(miRow, 3) = sBuf
            
            Flex.TextMatrix(miRow, 4) = .oSize
            Flex.TextMatrix(miRow, 7) = .oPrecision
            Flex.TextMatrix(miRow, 8) = .oScale
            Flex.TextMatrix(miRow, 11) = .oIDInit
            Flex.TextMatrix(miRow, 12) = .oIDInc
            
            Flex.Col = 5
            Set Flex.CellPicture = img(Abs(.oNull)).Picture
            
            Flex.Col = 9
            Set Flex.CellPicture = img(Abs(.oGuid)).Picture
            
        End With
        
    End If
    Set oType = Nothing
    cbo.Visible = False
    Flex.SetFocus
    If bAccept Then
        If iCol > -1 Then Flex.Col = iCol
        'Flex.Col = 3
    End If
    
    bAccept = False

End Sub

Private Sub cmd_Click(Index As Integer)
    
    Dim bConfirm As Boolean
    Dim i As Integer, iPoint2 As Integer
    Dim sBuf As String
    
    cbo.Visible = False
    tFlex.Visible = False
    
    Select Case Index
        Case 0, 2, 3, 4
            If bDirty Then
                'If MsgBox(ZLoadResString(239 + mgMulti) & vbLf & ZLoadResString(98 + mgMulti), vbOKCancel Or vbQuestion, App.EXEName) = vbCancel Then
                If MsgBox("Uncommitted Structure Changes" & vbLf & "Confirm Lose Changes", vbOKCancel Or vbQuestion, App.EXEName) = vbCancel Then
                    Flex.SetFocus
                    Exit Sub
                End If
            End If
            Select Case Index
                Case 0
                    Unload Me
                Case 2
                    ShowIndex
                Case 3
                    ShowTrigger
                Case 4
                    sBuf = Replace(sStuff, "[", "")
                    sBuf = Replace(sBuf, "]", "")
                
                    'LoadPermission sDBName, sBuf, act_Tbl
            End Select
        Case 1
            If bDirty Then
                bConfirm = True
                If colComputed.Count Then
                    With fResult
                        .tRes.Text = "Committ Structural Changes?" & String$(2, vbLf)
                        .tRes.Text = .tRes.Text & "Table contains Computed Fields; structural modification could raise Computed Fields invalidity." & String$(2, vbLf) & String$(20, "-") & vbLf & "Computed Fields:" & String$(2, vbLf)
                        .tRes.Text = .tRes.Text & "Column Name" & vbTab & "Computed Text" & vbLf
                        For i = 1 To colComputed.Count
                            iPoint2 = CInt(colComputed.Item(i))
                            .tRes.Text = .tRes.Text & colTBBase.Item(iPoint2).oName() & vbTab & colTBBase.Item(iPoint2).ComputedText() & vbLf & String$(20, "-") & vbLf
                        Next
                        .Action = act_Response
                        .Caption = "Warning Message about Tables"
                    End With
                    fResult.Show vbModal, Me
                    bConfirm = fResult.Confirm()
                    Unload fResult
                End If
            
                If bConfirm Then SaveTbl
            End If
            Flex.SetFocus
    End Select
    
End Sub

Private Sub Flex_DblClick()

    If Flex.MouseCol > 0 And (Flex.MouseRow > 0) Then

        If miRow = Flex.Rows - 1 Then
            Exit Sub
        End If
        If Flex.Col = 3 Then
            If colTB.Item(Flex.Row).IsComputed() Then
                Beep
                Exit Sub
            End If
            
            If Not cbo.Visible Then
                With Flex
                    cbo.ListIndex = 0
                    cbo.ListIndex = GetItem(.TextMatrix(.Row, .Col), cbo)
                    cbo.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth ', .CellHeight
                    cbo.Visible = True
                    cbo.SetFocus
                End With
            End If
        Else
            If Flex.Row <= colTB.Count Then FlexEdit vbKeySpace
        End If
    End If

End Sub

Private Sub Flex_KeyDown(KeyCode As Integer, Shift As Integer)

    Dim iRowP As Integer
    Dim bOK As Boolean
    Dim iPoint2 As Integer
    
    If KeyCode = 46 Then
        Debug.Print "Cancello"
        iRowP = Flex.Row
        If colTB.Count And iRowP <= colTB.Count Then
            Debug.Print colTB.Item(iRowP).oName
            bOK = True
            If Len(Trim$(colTB.Item(iRowP).oName)) Then
                bOK = MsgBox("Confirm Remove" & vbLf & colTB.Item(iRowP).oName(), vbQuestion Or vbOKCancel, App.EXEName) = vbOK
            End If
            If bOK Then
                If iRowP <= colTB.Count Then
                    If colTB.Item(iRowP).oStatus() < Added Then
                        iPoint2 = colTB.Item(iRowP).Point2()
                        If iPoint2 <> 0 Then colTBBase.Item(iPoint2).oStatus() = Delete
                        Debug.Print colTBBase.Item(iPoint2).oName
                        bDirty = True
                        'colTB.Item(iRowP).oStatus() = Delete
                    End If
                        
                    colTB.Remove iRowP
                    If Flex.Rows <= 3 Then
                        PrepareRow Flex.Rows - 2
                    Else
                        Flex.RemoveItem iRowP
                    End If
                    
                    If Flex.Rows <= 2 Then
                        Flex.Row = Flex.Rows - 1
                    Else
                        Flex.Row = 1
                        flex_RowColChange
                        If Flex.Rows - 1 = iRowP Then iRowP = iRowP - 1
                        Flex.Row = iRowP
                    End If
                    Flex.Col = 2
                    flex_RowColChange
                    
                End If
            End If
        End If
    End If

End Sub

Private Sub Flex_KeyPress(KeyAscii As Integer)

    Dim iCode As Integer
    
    iCode = KeyAscii
    KeyAscii = 0
                
    FlexEdit iCode

End Sub

Private Sub flex_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim P As POINTAPI
    Dim i As Integer
    Dim iRow As Integer, iCol As Integer
    Dim vComp As Variant
    Dim iUbound As Integer
    Dim sText As String
    Dim iPos As Integer
            
    If Button = vbRightButton Then
        If bEditable Then
            If (Flex.Rows > 3 Or Flex.Rows = 3 And colTB.Count > 0) And colTB.Item(Flex.Row).oName() <> "" Then
                
                If Not objServer.SaLogin Then
                    MsgBox "ADMIN Login requested", vbOKOnly Or vbInformation, App.EXEName
                Else
                 '   Dim M As New cPUpMenu
                 '   M.Add ZLoadResString(255 + mgMulti), 1
                 '   'M.Add "", 2, bSeparator:=True
                 '   'M.Add ZLoadResString(8 + mgMulti), 3
                 '   'If Flex.Col = 13 And colTB.Item(Flex.Row).IsComputed() Then
                 '   If colTB.Item(Flex.Row).IsComputed() Then
                 '       M.Add "", 4, bSeparator:=True
                 '       M.Add ZLoadResString(16 + mgMulti) & " " & ZLoadResString(237 + mgMulti), 5
                 '   End If
                 '
                 '
                 '   Call GetCursorPos(P)
                 '   i = M.Popup(Me.hWnd, P.x, P.Y)
                 '   M.Clear
                 '   Set M = Nothing
                 '
                 '   If i <> 0 Then
                 '       Select Case i
                 '           Case 1
                 '               With Flex
                 '                   iCol = .Col
                 '                   iRow = .Row
                 '                   .Col = 0
                 '                   Set Flex.CellPicture = Nothing
                 '                   .RowData(iRow) = 0
                 '                   .AddItem "", iRow
                 '                   PrepareRow iRow, iRow
                 '                   .Col = iCol
                 '               End With
                 '           Case 3
                 '               Flex.SetFocus
                 '               SendKeys "{DELETE}"
                 '           Case 5
                 '
                 '               With fResult
                 '                   .tRes.Text = colTB.Item(Flex.Row).ComputedText()
                 '                   '.Action = IIf(colTB.Item(Flex.Row).oStatus() >= Added, act_Computed, act_Null)
                 '                   .Action = act_Computed
                 '
                 '                   .Caption = ZLoadResString(94 + mgMulti) & " ['" & colTB.Item(Flex.Row).oName() & "']"
                 '               End With
                 '               Screen.MousePointer = vbDefault
                 '               fResult.Show vbModal, Me
                 '               If fResult.Confirm() Then
                 '                   sText = Trim$(fResult.tRes.Text)
                 '                   vComp = Split(sText, vbLf)
                 '                   sText = ""
                 '                   iUbound = UBound(vComp)
                 '                   For iCol = 0 To iUbound
                 '                       iPos = InStr(vComp(iCol), vbCr)
                 '                       If iPos Then Mid$(vComp(iCol), iPos, 1) = " "
                 '                       vComp(iCol) = Trim$(vComp(iCol))
                 '                       If Len(vComp(iCol)) Then sText = sText & vComp(iCol) & " "
                 '                   Next
                 '                   sText = Trim$(sText)
                 '                   colTB.Item(Flex.Row).ComputedText() = sText
                 '                   colTB.Item(Flex.Row).oStatus() = Changed
                 '                   If Len(sText) Then colTB.Item(Flex.Row).oDefault() = ""
                 '                   bDirty = True
                 '               End If
                 '               Unload fResult
                 '
                 '               With Flex
                 '                   iCol = .Col
                 '                   .Col = 13
                 '                   Set Flex.CellPicture = img(-colTB.Item(Flex.Row).IsComputed()).Picture
                 '                   .Col = iCol
                 '               End With
                 '
                 '       End Select
                 '   End If
                End If
            End If
        Else
            'Non valido per SystemObjects
            MsgBox "Unavailable for System Objects", vbOKOnly Or vbInformation, App.EXEName
        End If
    End If
        
End Sub

Private Sub flex_RowColChange()

    Dim iRowP As Integer
    Dim iCol As Integer
    Static b As Boolean
    Dim bNLine As Boolean
       
    If Not bLoading Then
        If Not b Then
            b = True
            With Flex
                If .Row <> miRow Or (.RowData(.Row) = 0) Then
                
                    iCol = .Col
                    If .Row = .Rows - 1 Then
                        bNLine = AddField()
                    ElseIf .Row = .Rows - 3 Then
                        Debug.Print colTB.Count
                        If .Rows - 2 <= colTB.Count Then
                            If Trim$(colTB.Item(.Rows - 2).oName()) = "" And colTB.Item(.Rows - 2).oStatus() >= Added Then
                                colTB.Remove .Rows - 2
                                .RemoveItem .Rows - 2
                            End If
                            
                        End If
                    End If
                    If .Row <> miRow Then
                        If miRow > 0 And miRow <= colTB.Count Then
                            If colTB.Item(miRow).oName() = "" And colTB.Item(miRow).oStatus >= Added Then
                                colTB.Remove miRow
                                If .Rows <= 3 Then
                                    PrepareRow .Rows - 2
                                Else
                                    .RemoveItem miRow
                                End If
                                b = False
                                iRowP = miRow
                                If .Rows <= 2 Then
                                    .Row = Flex.Rows - 1
                                Else
                                    .Row = 1
                                    flex_RowColChange
                                    If .Rows - 1 = iRowP Then iRowP = iRowP - 1
                                    .Row = iRowP
                                End If
                                Flex.Col = iCol
                                flex_RowColChange
                                Exit Sub
                            End If
                        End If
                    End If
                                        
                    iRowP = .Row
                    If miRow > .Rows - 1 Then miRow = .Rows - 1
                    .Row = miRow
                    .Col = 0
                    Set Flex.CellPicture = Nothing
                    .RowData(.Row) = 0
                                        
                    .Row = iRowP
                    Set Flex.CellPicture = img(2).Picture
                    .CellPictureAlignment = flexAlignCenterCenter
                    .RowData(.Row) = 1
                    
                    .Col = iCol
                    miRow = iRowP
                    
                    Debug.Print colTB.Count
                End If

                If .Col = 3 Then
                    If Not colTB.Item(.Row).IsComputed() Then
                
                    'If colTB.Item(.Row).oStatus() = Added Then
                        cbo.ListIndex = 0
                        cbo.ListIndex = GetItem(.TextMatrix(.Row, .Col), cbo)
                        cbo.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth ', .CellHeight
                        cbo.Visible = True
                        cbo.SetFocus
                    End If
                End If

            End With
            b = False
        End If
    End If

End Sub

Private Sub Flex_Scroll()
    cbo.Visible = False
    tFlex.Visible = False
End Sub

Private Sub Form_Activate()

    Static bFirst As Boolean
    Dim i As Integer, iPoint2 As Integer
            
    If Not bFirst Then
        bFirst = True
        If mbExit Then
            Unload Me
            Exit Sub
        Else
            If colComputed.Count Then
                With fResult
                    .tRes.Text = "Table contains Computed Fields; structural modification could raise Computed Fields invalidity." & String$(2, vbLf) & String$(20, "-") & vbLf & "Computed Fields:" & String$(2, vbLf)
                    .tRes.Text = .tRes.Text & "Column Name" & vbTab & "Computed Text" & vbLf
                    For i = 1 To colComputed.Count
                        iPoint2 = CInt(colComputed.Item(i))
                        .tRes.Text = .tRes.Text & colTBBase.Item(iPoint2).oName() & vbTab & colTBBase.Item(iPoint2).ComputedText() & vbLf & String$(20, "-") & vbLf
                    Next
                    .Action = act_Null
                    .Caption = "Warning Message about Tables"
                End With
                Screen.MousePointer = vbDefault
                fResult.Show vbModal, Me
            End If
        End If
    End If
End Sub

Private Sub Form_Initialize()
    bEditable = True
End Sub

Private Sub Form_Load()
    
    'cmd(0).Caption = ZLoadResString(1 + mgMulti)
    'cmd(1).Caption = ZLoadResString(29 + mgMulti)
    'cmd(2).Caption = ZLoadResString(220 + mgMulti)
    'cmd(4).Caption = ZLoadResString(500 + mgMulti)
        
    'CenterForm Me

End Sub

Private Sub Form_Resize()

    Static b As Boolean
    If Not b Then
        b = True
        On Error Resume Next
        If Me.Width < 6390 Then Me.Width = 6390
        If Me.Height < 5325 Then Me.Height = 5235
        SizeControls
        b = False
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)

    Set colComputed = Nothing
    Set colTBBase = Nothing
    Set colTB = Nothing
    Set fTBDes = Nothing
End Sub
Private Sub FlexEdit(KeyAscii As Integer)
    
    Dim bEdit As Boolean
    Dim sBuf As String
    Dim iImg As Integer, iLen As Integer, iElem As Integer
    
    iTmpType = am_String
    bAcceptSpace = False
    
    If Not objServer.SaLogin Then
        Beep
        Exit Sub
    End If
    If sStuff = "dbo" Then
        Exit Sub
    ElseIf Not bEditable Then
        Exit Sub
    End If
    miRow = Flex.Row - 1
    sBuf = Flex.Text
    
    bEdit = True

    miRow = Flex.Row
    bEdit = False

    With colTB.Item(miRow)
        ReDim Elem(0) As PageElement
        Select Case Flex.Col
            Case 2, 6 'Name Default
                iTmpType = am_String
                Elem(0).iType = am_String
                iLen = 20
                bEdit = True
                If Flex.Col = 6 Then
                    bAcceptSpace = True
                    bEdit = Not colTB.Item(miRow).IsComputed() And Not colTB.Item(miRow).IsUDT()
                End If
            Case 4  'Size
                If .isOSizeble() Then
                    iTmpType = am_Long
                    Elem(0).iType = am_Long
                    iLen = 3
                    bEdit = True
                    bEdit = Not colTB.Item(miRow).IsUDT()
                End If
            Case 5  'Null
                '// sempre Nullable se in Add Mode, anche se si
                '   dovrebbe anche testare se non esistono righe
                If (.oStatus() >= Added And mbNewTbl) Or (Len(.oDefault()) <> 0) Then
                    iTmpType = am_Bool
                    Elem(0).iType = am_Bool
                    bEdit = True
                    bEdit = Not colTB.Item(miRow).IsUDT()
                End If
            Case 7  'Precision
                If .isONumeric Then
                    iTmpType = am_Long
                    Elem(0).iType = am_Long
                    iLen = 2
                    bEdit = True
                    bEdit = Not colTB.Item(miRow).IsUDT()
                End If
            Case 8  'Scale
                If .isODecimal Then
                    iTmpType = am_Long
                    Elem(0).iType = am_Long
                    iLen = 2
                    bEdit = True
                    bEdit = Not colTB.Item(miRow).IsUDT()
                End If
            Case 10 'Identity
                If .oStatus() >= Added Then
                    If .CanBeInt() Then
                        iTmpType = am_Bool
                        Elem(0).iType = am_Bool
                        bEdit = True
                    End If
                End If
            Case 11, 12 'IdentitySeed Increment
                If .oStatus() >= Added Then
                    If .oIdentity() Then
                        iTmpType = am_Long
                        Elem(0).iType = am_Long
                        iLen = 7
                        bEdit = True
                    End If
                End If
            Case 13 'Computed Text
                'If .oStatus() >= Added Or (.IsComputed()) Then
                    iTmpType = am_Bool
                    Elem(0).iType = am_Bool
                    bEdit = True
                'End If
        End Select
    
        If iElem < 0 Then Exit Sub
        If bEdit Then
            Select Case KeyAscii
                Case vbKeyEscape, vbKeyReturn
                    bEdit = False
                Case 0 To 32
                    If (iTmpType And am_Bool) = am_Bool Then
                        If Flex.Col = 5 Then
                            iImg = 1 - (-.oNull())
                            .oNull() = iImg
                        ElseIf Flex.Col = 10 Then
                            iImg = 1 - (-.oIdentity())
                            If iImg = 0 Then
                                .oIDInc() = 0
                                .oIDInit() = 0
                            End If
                            .oIdentity() = iImg
                        ElseIf Flex.Col = 13 Then
                            iImg = 1 - (-.IsComputed())
                            .IsComputed() = iImg
                            If iImg Then
                                colTB.Item(miRow).oDefault() = ""
                                Flex.TextMatrix(miRow, 6) = ""
                            End If
                        End If
                        Set Flex.CellPicture = img(iImg).Picture
                        bEdit = False
                        bDirty = True
                        cmd(1).Enabled = True
                        If colTB.Item(miRow).oStatus() = NoVar Then colTB.Item(miRow).oStatus() = Changed
                    End If
            End Select
        End If
    End With
    If bEdit Then
        tFlex.MaxLength = 0
        tFlex.Text = ""
        tFlex.MaxLength = iLen
        tFlex.Text = sBuf

        tFlex.SelStart = 0
        With Flex
            tFlex.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
        End With
        tFlex.Visible = True
        tFlex.ZOrder
        tFlex.SetFocus

        SendKeys Chr$(KeyAscii)
    End If
End Sub

Public Sub LoadTbl()

    Dim oTB As SQLDMO.Table
    Dim oCol As SQLDMO.Column
    Dim oDB As SQLDMO.Database
    Dim iCount As Integer, i As Integer
    Dim oType As SQLDMO.SystemDatatype
    Dim bUDT As Boolean, sUDTName As String
    Dim bIsNum As Boolean
   
    Dim oField As cRow, oNField As cRow
           
    Screen.MousePointer = vbHourglass

    iCount = objServer.Databases(sDBName).SystemDatatypes.Count
    
    With objServer.Databases(sDBName)
        For i = 1 To iCount
            cbo.AddItem .SystemDatatypes(i).Name
        Next
        For i = 1 To .UserDefinedDatatypes.Count
            cbo.AddItem .UserDefinedDatatypes(i).Name & " (" & .UserDefinedDatatypes(i).BaseType & ")"
            cbo.ItemData(cbo.NewIndex) = True
        Next
    End With
    
    
    bDirty = False
        
    Flex.RowHeightMin = cbo.Height
            
    Set colTB = Nothing
    Set colTBBase = Nothing
    
    Set colTB = New Collection
    Set colTBBase = New Collection
    Set colComputed = New Collection
    
    If Not mbNewTbl Then
        Me.Caption = "Table Design" & " '" & sStuff & "'"
        Set oDB = objServer.Databases(sDBName)
        Set oTB = oDB.Tables(sStuff)
        bEditable = oTB.SystemObject = False
        cmd(1).Visible = bEditable
        cmd(1).Enabled = bEditable
        iCount = 1
        For Each oCol In oTB.Columns
            Set oField = New cRow
            Set oNField = New cRow
            With oCol
                sUDTName = ""
                bIsNum = False
                On Local Error Resume Next
                Set oType = objServer.Databases(sDBName).SystemDatatypes(.Datatype)
                bUDT = Err.Number <> 0
                On Local Error GoTo 0
                oField.oPkey() = .InPrimaryKey
                oField.oIdentity() = .Identity
                oField.oName() = .Name
                oField.oGuid() = .IsRowGuidCol
                oField.oIDInit() = .IdentitySeed
                oField.oIDInc() = .IdentityIncrement
                oField.IsComputed() = .IsComputed
                
                If Not bUDT Then
                    oField.oType() = .Datatype
                    oField.oNull() = .AllowNulls
                    oField.oDefault() = .DRIDefault.Text
                    oField.oPrecision() = .NumericPrecision
                    oField.oScale() = .NumericScale
                    oField.oSize() = .Length
                Else
                    oField.IsUDT() = bUDT
                    oField.UdtName() = .Datatype
                    oField.oType() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).BaseType
                    oField.oNull() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).AllowNulls
                    oField.oDefault() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).Default
                                        
                    
                    If objServer.Databases(sDBName).SystemDatatypes(objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).BaseType).IsNumeric Then
                        bIsNum = True
                        oField.oPrecision() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).NumericPrecision
                        oField.oScale() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).NumericScale
                    End If
                    oField.oSize() = objServer.Databases(sDBName).UserDefinedDatatypes(.Datatype).MaxSize
                End If
                
                If .IsComputed Then
                    oField.ComputedText() = .ComputedText
                    colComputed.Add iCount
                End If
                
                oNField.oPkey() = .InPrimaryKey
                oNField.oIdentity() = .Identity
                oNField.oName() = .Name
                
                If Not bUDT Then
                    oNField.oType() = oField.oType()
                    oNField.oNull() = oField.oNull()
                    oNField.oDefault() = oField.oDefault()
                    oNField.oPrecision() = oField.oPrecision()
                    oNField.oScale() = oField.oScale()
                Else
                    oNField.IsUDT() = bUDT
                    oNField.UdtName() = oField.UdtName()
                    oNField.oType() = oField.oType()
                    oNField.oNull() = oField.oNull()
                    oNField.oDefault() = oField.oDefault()
                    
                    If bIsNum Then
                        oNField.oPrecision() = oField.oPrecision()
                        oNField.oScale() = oField.oScale()
                    End If
                    'oNField.oSize() = oField.oSize()
    
                End If
                oNField.oSize() = oField.oSize()
                
                oNField.oGuid() = .IsRowGuidCol
                oNField.oIDInit() = .IdentitySeed
                oNField.oIDInc() = .IdentityIncrement
                oNField.IsComputed() = .IsComputed
                If .IsComputed Then oNField.ComputedText() = .ComputedText
                oNField.Point2() = iCount
            End With
            
            colTBBase.Add oField
            colTB.Add oNField

            iCount = iCount + 1
        Next
    Else
        'Me.Caption = ZLoadResString(18 + mgMulti)
        
        Dim bConfirm As Boolean
                
        Screen.MousePointer = vbDefault
        fPwd.Action() = act_Tbl
        'fPwd.Caption = ZLoadResString(18 + mgMulti) & " ..."
        fPwd.Stuff() = "Table_1"
        fPwd.Show vbModal, Me
        bConfirm = fPwd.Confirm()
        If bConfirm Then sStuff = fPwd.Stuff()
        Unload fPwd
        If Not bConfirm Then mbExit = True
    End If
    Set oType = Nothing
    
    Me.Width = 6500
    'CenterForm Me
    
    Set oField = Nothing
    Set oNField = Nothing
    Set oCol = Nothing
    Set oTB = Nothing
    Set oDB = Nothing
    Screen.MousePointer = vbDefault
      
    If Not mbNewTbl Then
        cmd(2).Visible = bEditable
        cmd(2).Enabled = bEditable
        cmd(3).Visible = bEditable
        cmd(3).Enabled = bEditable
        cmd(4).Visible = bEditable
        cmd(4).Enabled = bEditable 'And GetMembership(db_SecurAdm, sDBName)
        
    Else
        cmd(2).Visible = False
        cmd(2).Enabled = False
        cmd(3).Visible = False
        cmd(3).Enabled = False
        cmd(4).Visible = False
    End If
    
    If Not mbExit Then FillTblFlex
    
    Screen.MousePointer = vbDefault

End Sub

Private Sub FillTblFlex()

    Dim i As Integer, l As Integer
    Dim oCol As cRow
    Dim sBuf As String
    
    With Flex
        bLoading = True
        .Redraw = False
        .Clear
        .FixedCols = 0
        .Cols = 14
        .Rows = 1
        .Clear
        
        '.TextMatrix(0, 1) = ZLoadResString(225 + mgMulti)
        '.TextMatrix(0, 2) = ZLoadResString(226 + mgMulti)
        '.TextMatrix(0, 3) = ZLoadResString(227 + mgMulti)
        '.TextMatrix(0, 4) = ZLoadResString(228 + mgMulti)
        '.TextMatrix(0, 5) = ZLoadResString(229 + mgMulti)
        '.TextMatrix(0, 6) = ZLoadResString(230 + mgMulti)
        '.TextMatrix(0, 7) = ZLoadResString(231 + mgMulti)
        '.TextMatrix(0, 8) = ZLoadResString(232 + mgMulti)
        '.TextMatrix(0, 9) = ZLoadResString(233 + mgMulti)
        '.TextMatrix(0, 10) = ZLoadResString(234 + mgMulti)
        '.TextMatrix(0, 11) = ZLoadResString(235 + mgMulti)
        '.TextMatrix(0, 12) = ZLoadResString(236 + mgMulti)
        '.TextMatrix(0, 13) = ZLoadResString(237 + mgMulti)
        
        .ColWidth(0) = 300
        .ColWidth(1) = 400
        .ColWidth(2) = 2000
        .ColWidth(3) = 1200
        .ColWidth(4) = 600
        .ColWidth(5) = 400
    End With
            
    i = colTB.Count
    If i > 0 Then
        For l = 1 To i
            Set oCol = colTB.Item(l)
            sBuf = oCol.oType()
            If oCol.IsUDT() Then sBuf = oCol.UdtName() & " (" & sBuf & ")"
            Flex.AddItem vbTab & vbTab & oCol.oName & vbTab & sBuf & vbTab & oCol.oSize & vbTab & vbTab & oCol.oDefault & vbTab & oCol.oPrecision & vbTab & oCol.oScale & vbTab & vbTab & vbTab & oCol.oIDInit & vbTab & oCol.oIDInc
            Flex.Col = 1
            Flex.Row = Flex.Rows - 1
            Set Flex.CellPicture = img(Abs(oCol.oPkey)).Picture
            Flex.Col = 5
            Set Flex.CellPicture = img(Abs(oCol.oNull)).Picture
            
            Flex.Col = 9
            Set Flex.CellPicture = img(Abs(oCol.oGuid)).Picture
            Flex.Col = 10
            Set Flex.CellPicture = img(Abs(oCol.oIdentity)).Picture
            Flex.Col = 13
            Set Flex.CellPicture = img(Abs(oCol.IsComputed)).Picture
        Next
    Else
        Flex.AddItem ""
        PrepareRow Flex.Rows - 1
    End If

    Flex.AddItem ""
                    
    With Flex
        .AllowUserResizing = flexResizeColumns
        .AllowBigSelection = False
        .ScrollBars = flexScrollBarBoth
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(0) = flexAlignRightCenter

        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(6) = flexAlignLeftCenter
        .ColAlignment(7) = flexAlignRightCenter
        .FixedRows = 1
        .FixedCols = 1
        
        .Redraw = True
        miRow = 0
        .TopRow = 1
        .Row = 1
        bLoading = False
        flex_RowColChange
    End With
    
End Sub

Private Sub tFlex_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyUp Then
        KeyCode = 0
        If miRow > 0 Then
            Flex.Row = miRow
            Flex.SetFocus
        End If
    ElseIf KeyCode = vbKeyDown Then
        If miRow < Flex.Rows - 2 Then
            Flex.Row = miRow + 2
            Flex.SetFocus
        End If
    Else
        If (iTmpType And am_Dec) = am_Dec Then
            'Decimal_kDown tFlex, KeyCode
        ElseIf (iTmpType And am_Long) = am_Long Then
            'Digit_KDown tFlex, KeyCode
        'ElseIf (iTmpType And am_Date) = am_Date Then
            'Data_KDown tFlex, KeyCode, Left$(kYEAR, Elem(miRow).iLen)
        '    Data_KDown tFlex, KeyCode, Left$(kYEAR, iLen)
        ElseIf (iTmpType And am_String) = am_String Then
        End If
    End If
End Sub
Private Sub tFlex_KeyPress(KeyAscii As Integer)
    
    Select Case KeyAscii
        Case 60, 64, 124, 91, 93  '<>|[]
            KeyAscii = 0
        Case vbKeyEscape
            tFlex = Flex.Text
            Flex.SetFocus
            KeyAscii = 0
        Case vbKeyReturn
            bAccept = True
            Flex.SetFocus
            KeyAscii = 0
        Case vbKeyBack
            If (iTmpType And am_Dec) = am_Dec Then
                'Decimal_kPress tFlex, KeyAscii
            ElseIf (iTmpType And am_Long) = am_Long Then
                'Digit_KPress tFlex, KeyAscii
            'ElseIf (iTmpType And am_Date) = am_Date Then
                'Data_KPress tFlex, KeyAscii, Left$(kYEAR, Elem(iElem).iLen)
            '    Data_KPress tFlex, KeyAscii, Left$(kYEAR, iLen)
            ElseIf (iTmpType And am_String) = am_String Then

            End If
        Case vbKeySpace
            If Not bAcceptSpace Then KeyAscii = 0
        Case Else
            If (iTmpType And am_Dec) = am_Dec Then
                'Decimal_kPress tFlex, KeyAscii
            ElseIf (iTmpType And am_Long) = am_Long Then
                'Digit_KPress tFlex, KeyAscii
            'ElseIf (iTmpType And am_Date) = am_Date Then
                'Data_KPress tFlex, KeyAscii, Left$(kYEAR, Elem(iElem).iLen)
            '    Data_KPress tFlex, KeyAscii, Left$(kYEAR, iLen)
            ElseIf (iTmpType And am_String) = am_String Then
                Select Case KeyAscii
                    Case 33, 34, 39 To 47, 61, 63
                        If Flex.Col = 2 Then KeyAscii = 0
                End Select
                'OverStrike tFlex
            End If
    End Select

End Sub
Private Sub tFlex_LostFocus()
    
    Dim iCol As Integer
    Dim lVal As Long
    Dim bUpdate As Boolean
    Dim sBuf As String
    
    If bAccept Then
        sBuf = Trim$(tFlex.Text)
        tFlex.Text = sBuf
        iCol = Flex.Col
        Select Case iCol
            Case 2  'Nome
                If Len(sBuf) Then
                    If AddFld2Coll(Nothing, sBuf, miRow) Then
                        If colTB.Item(miRow).oName() <> sBuf Then
                            If colTB.Item(miRow).oStatus() < Added Then colTB.Item(miRow).oStatus() = Changed
                        End If
                        colTB.Item(miRow).oName() = sBuf
                        bUpdate = True
                    Else
                        bAccept = False
                    End If
                End If
            Case 6  'Default
                colTB.Item(miRow).oDefault() = sBuf
                If colTB.Item(miRow).oStatus() < Added Then colTB.Item(miRow).oStatus() = Changed
                If (colTB.Item(miRow).oStatus() < Added And Not mbNewTbl And Len(sBuf) = 0) Then
                    colTB.Item(miRow).oNull() = True
                    Flex.Col = 5
                    Set Flex.CellPicture = img(1).Picture
                    Flex.Col = iCol
                End If

                bUpdate = True
            Case 4  'Size
                If Val(sBuf) Then
                    colTB.Item(miRow).oSize() = Val(sBuf)
                    If colTB.Item(miRow).oStatus() < Added Then colTB.Item(miRow).oStatus() = Changed
                    bUpdate = True
                End If
            Case 7
                lVal = Val(sBuf)
                If lVal > 0 And lVal < 29 Then
                    colTB.Item(miRow).oPrecision() = lVal
                    If colTB.Item(miRow).oStatus() < Added Then colTB.Item(miRow).oStatus() = Changed
                    bUpdate = True
                Else
                    MsgBox "Precision value must be between 1 and 28", vbInformation Or vbOKOnly, App.EXEName
                End If
            Case 8
                lVal = Val(sBuf)
                If lVal < 29 Then
                    colTB.Item(miRow).oScale() = lVal
                    If colTB.Item(miRow).oStatus() < Added Then colTB.Item(miRow).oStatus() = Changed
                    bUpdate = True
                Else
                    MsgBox "Scale value must be between 0 and 28", vbInformation Or vbOKOnly, App.EXEName
                End If
            Case 11
                lVal = CInt(sBuf) 'ValInt(sBuf)
                colTB.Item(miRow).oIDInit() = lVal
                bUpdate = True
            Case 12
                lVal = CInt(sBuf) 'ValInt(sBuf)
                colTB.Item(miRow).oIDInc() = lVal
                bUpdate = True

        End Select
    End If
    If bUpdate Then
        Debug.Print Flex.Rows
        Debug.Print Flex.Cols
        
        Flex.TextMatrix(miRow, iCol) = tFlex
        bDirty = True
        cmd(1).Enabled = True
        
    Else
        If bAccept Then Beep
    End If
    
    bAccept = False
    tFlex.Visible = False
    Flex.SetFocus
    
End Sub
Private Sub SizeControls()
    
    Dim l As Long, i As Integer

    l = Me.ScaleWidth \ 4 - cmd(0).Width
    cmd(0).Top = Me.ScaleHeight - (cmd(0).Height + 50)
    
    For i = 1 To 4
        cmd(i).Top = cmd(0).Top
        cmd(i).Left = cmd(0).Left + (i * (cmd(0).Width + 15))
    Next
        
    Flex.Height = cmd(0).Top - 50 - Flex.Top
    Flex.Top = 0
    Flex.Left = 0
    Flex.Width = Me.ScaleWidth - (2 * Flex.Left)
            
End Sub
Private Function AddField(Optional ByVal iRow As Integer = -1) As Boolean

    Dim lErr As Long, sErr As String
    Dim iRowP As Integer
    Dim iWork As Integer
    
    If iRow > 0 Then
        iWork = iRow
    Else
        iWork = Flex.Rows - 2
    End If
    If colTB.Count > 100 Then
        MsgBox "Limit of " & colTB.Count & " Columns reached for Table: " & sStuff, vbInformation Or vbOKOnly, App.EXEName
    Else
        With Flex
            iRowP = .Rows - 1
            If Trim$(.TextMatrix(iWork, 2)) <> "" Then
                PrepareRow iWork + 1
                
                If lErr <> 0 Then
                    MsgBox "Adding Column " & colTB.Item(iWork + 1).oName & vbLf & "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
                    If .Rows > 2 Then
                        .RemoveItem .Rows - 1
                    Else
                        .AddItem ""
                        .RemoveItem .Rows - 2
                    End If
                    .Col = 1
                End If
            
                .AddItem ""
                AddField = True
            End If
            .Row = .Rows - 2
        End With
        
    End If

End Function

Private Sub ShowIndex()
MsgBox "ShowIndex()"
    'fIndex.DataNames sDBName, sStuff
    'fIndex.Caption = fIndex.Caption & ZLoadResString(247 + mgMulti) & "  '" & sStuff & "' - Database '" & sDBName & "'"
    
    'fIndex.Show vbModal, Me
    'LoadTbl
    
End Sub
Private Sub ShowTrigger()
    fResult.Caption = "Trigger for Table" & " '" & sStuff & "'"
    fResult.Action = act_Tri
    fResult.Stuff_Trigger sDBName, sStuff
    fResult.Show vbModal, Me
End Sub
Public Property Let Stuff(ByVal sVal As String)
    sStuff = sVal
End Property

Private Sub PrepareRow(ByVal iRowP As Integer, Optional ByVal iForceR As Integer = 0)

    With Flex
        .TextMatrix(iRowP, 2) = ""
        .TextMatrix(iRowP, 3) = "varchar"
        .TextMatrix(iRowP, 4) = 10
        .TextMatrix(iRowP, 6) = ""
        .TextMatrix(iRowP, 7) = 0
        .TextMatrix(iRowP, 8) = 0
        .TextMatrix(iRowP, 11) = 0
        .TextMatrix(iRowP, 12) = 0

        .Row = iRowP
        .Col = 1
        Set Flex.CellPicture = img(0).Picture
        .Col = 5
        Set Flex.CellPicture = img(1).Picture
                   
        .Col = 9
        Set Flex.CellPicture = img(0).Picture
        .Col = 10
        Set Flex.CellPicture = img(0).Picture
        .Col = 13
        Set Flex.CellPicture = img(0).Picture
        
        .Col = 0
        Set Flex.CellPicture = img(2).Picture
        .CellPictureAlignment = flexAlignCenterCenter

        Dim objF As cRow
        Set objF = New cRow

        objF.oStatus() = IIf(iForceR = 0, Added, Inserted)
        Debug.Print colTB.Count
        Call AddFld2Coll(objF, iForceR:=iForceR)
        Set objF = Nothing
    End With

End Sub
Private Function AddFld2Coll(Optional nObjF As cRow, _
                        Optional sBuffer As String = "", _
                        Optional ByVal iRow As Integer = 0, _
                        Optional ByVal iForceR As Integer = 0) As Boolean

    Dim i As Integer
    Dim lErr As Long, sErr As String
    Dim sTmp As String
    
    sTmp = UCase$(sBuffer)
    For i = 1 To colTB.Count
        Debug.Print i; UCase$(colTB.Item(i).oName())
        If iRow <> 0 Then
            If sTmp = UCase$(colTB.Item(i).oName()) And iRow <> i Then
                'lErr = Err_Free
                Exit For
            End If
        Else
            If UCase$(nObjF.oName()) = UCase$(colTB.Item(i).oName()) Then
                'lErr = Err_Free
                Exit For
            End If
        End If
    Next

    If lErr Then
        lErr = 457
        sErr = "Object already exist with same name"
        If iRow = 0 Then
            sTmp = nObjF.oName()
        Else
            sTmp = sBuffer
        End If
    Else
        If iRow = 0 Then
            On Local Error Resume Next
            If iForceR = 0 Then
                colTB.Add nObjF  ', objF.oName
            Else
                colTB.Add nObjF, before:=iForceR
            End If
            lErr = Err.Number
            sErr = Err.Description
            On Local Error GoTo 0
            sTmp = nObjF.oName()
        End If
    End If
    
    If lErr <> 0 Then
        MsgBox "Adding Column " & " [" & sTmp & "]" & vbLf & "Error " & lErr & vbLf & sErr, vbInformation Or vbOKOnly, App.EXEName
    Else
        AddFld2Coll = True
    End If
    
End Function
Private Function GetFldName(ByVal iFldPos As Integer) As String

    Dim i As Integer
    Dim sFld As String
    
    If Not colTBBase.Item(iFldPos).oStatus = Delete Then
        For i = 1 To colTB.Count
            If colTB.Item(i).Point2() = iFldPos Then
                If Not colTB.Item(i).IsComputed() Then sFld = colTB.Item(i).oName()
                'sFld = colTB.Item(i).oName()
                Exit For
            End If
        Next
    End If
    GetFldName = sFld
    
End Function
'Private Function Qry2Var(oQry As SQLDMO.QueryResults, Optional ByVal bRetColName As Boolean = False) As Variant
'
'    Dim iCols As Integer, lRows As Long
'    Dim i As Integer, l As Long
'    Dim lCurR As Long
'    Dim varArray As Variant
'
'    Debug.Print oQry Is Nothing
'    If Not oQry Is Nothing Then
'        If oQry.ResultSets <> 0 Then
'            oQry.CurrentResultSet = 1
'            iCols = oQry.Columns
'            lRows = oQry.Rows - 1
'            lRows = IIf(bRetColName, lRows + 1, lRows)
'            If lRows >= 0 Then
'            'ReDim varArray(1 To iCols, IIf(Not bRetColName, lRows, lRows - 1)) As Variant
'                ReDim varArray(iCols - 1, lRows) As Variant
'
'                If bRetColName Then
'                    For i = 1 To iCols - 1
'                        varArray(i - 1, lCurR) = oQry.ColumnName(i)
'                    Next
'                    lCurR = 1
'                End If
'
'                On Local Error Resume Next
'                For l = 1 To lRows + 1
'                     For i = 1 To iCols
'                        Select Case oQry.ColumnType(i)
'                            Case SQLDMO_DTypeUChar, SQLDMO_DTypeChar, SQLDMO_DTypeUVarchar, SQLDMO_DTypeVarchar
'                                varArray(i - 1, lCurR) = CStr(oQry.GetColumnString(l, i)) 'oQry.ColumnName(i)
'                            Case SQLDMO_DTypeMoney, SQLDMO_DTypeMoney
'                                varArray(i - 1, lCurR) = CCur(oQry.GetColumnDouble(l, i))
'                            Case SQLDMO_DTypeFloat4, SQLDMO_DTypeFloat8
'                                varArray(i - 1, lCurR) = CDbl(oQry.GetColumnDouble(l, i))
'                            Case SQLDMO_DTypeDateTime, SQLDMO_DTypeDateTime4
'                                varArray(i - 1, lCurR) = CDate(oQry.GetColumnDate(l, i))
'
'                            'Aggiunto Case 2 perche' altrimenti non carica colonne Identity
'                            'anche se NON e' un valore listato tra le costanti
'                            Case SQLDMO_DTypeInt1, SQLDMO_DTypeInt2, SQLDMO_DTypeInt4, 2
'                                varArray(i - 1, lCurR) = CLng(oQry.GetColumnLong(l, i))
'                            Case SQLDMO_DTypeBit
'                                varArray(i - 1, lCurR) = CBool(oQry.GetColumnBool(l, i))
'                        End Select
'                    Next
'                    lCurR = lCurR + 1
'                Next
'            End If
'        End If
'        On Local Error GoTo 0
'    End If
''    If lCurR = 0 And IsEmpty(varArray(1, 0)) Then
''        varArray = vbEmpty
''    End If
'    Qry2Var = varArray
'
'End Function

Private Function ScriptTriggers(oDB As SQLDMO.Database, oTable As SQLDMO.Table) As Collection
Dim sfileName As String
Dim x As SQLDMO_SCRIPT_TYPE
Dim Y As SQLDMO_SCRIPT2_TYPE
Dim oTrans As SQLDMO.Transfer
Dim oCol As New Collection

Dim i As Integer
    
MsgBox "ScriptTriggers()"
    
    For i = 1 To oTable.Triggers.Count
        Set oTrans = New SQLDMO.Transfer

        Y = SQLDMOScript2_AnsiFile
        x = SQLDMOScript_Default

        x = x Or SQLDMOScript_AppendToFile
        'oTrans.IncludeDependencies = True
        'x = x Or SQLDMOScript_IncludeHeaders

        x = x Or SQLDMOScript_ObjectPermissions Or SQLDMOScript_DatabasePermissions Or SQLDMOScript_Permissions
        x = x Or SQLDMOScript_Triggers


        sfileName = GetTmpFile("tmp")
        If Len(sfileName) Then

            oTrans.ScriptType = x
            oTrans.Script2Type = Y
            oTrans.AddObjectByName oTable.Triggers.Item(i).Name, SQLDMOObj_Trigger
            Call oDB.ScriptTransfer(oTrans, SQLDMOXfrFile_SingleFile, sfileName)
            oCol.Add sfileName
        End If
    Next

    Set ScriptTriggers = oCol

End Function
Private Function GetTmpFile(sTempFile As String) As String

    Dim numOfBytes As Long
    Dim buf As String
    Dim hFile As Long
MsgBox "GetTmpFile"
    On Local Error Resume Next
'    hFile = lopen(sTempFile, 0)
'    numOfBytes = GetFileSize(hFile, ByVal 0&)
'    buf = Space(numOfBytes)
'    If Err.Number = 0 Then
'        lread hFile, buf, numOfBytes
'    End If
'    Debug.Print buf

'    lclose (hFile)
'    On Local Error GoTo 0
'    GetTmpFile = buf

End Function


Private Function LoadCollIDX(oDB As SQLDMO.Database, oTable As SQLDMO.Table, ByVal iType As idxType, Optional ByVal sErrFile As String = "") As Collection
    
    Dim oCol As New Collection
    Dim oIdx As SQLDMO.Index
    Dim oKey As SQLDMO.Key
    Dim oCheck As SQLDMO.Check
    Dim oObj As cIDX
    'Dim oList As SQLDMO.SQLObjectList
    Dim sBuf As String
    Dim bOrphan As Boolean
    Dim oColumn As SQLDMO.Column
    Dim oQry As SQLDMO.QueryResults
    Dim vVar As Variant, iColV As Integer, iRowV As Integer
    Dim iRl As Integer
    Dim oRefTB As SQLDMO.Table
    Dim lErr As Long, sErr As String, sObjSpec As String
    
    Dim i As Integer
    
MsgBox "LoadCollIDX"
'    If iType = db_idx Then
'        For Each oIdx In oTable.Indexes
'            If ((oIdx.Type And SQLDMOIndex_DRIIndex) <> SQLDMOIndex_DRIIndex) And ((oIdx.Type And SQLDMOIndex_Hypothetical) <> SQLDMOIndex_Hypothetical) Then
'                bOrphan = False
'                Set oObj = New cIDX
'
'                oObj.oName() = oIdx.Name
'                oObj.oType() = iType
'                'Set oList = oIdx.ListIndexedColumns
'
'                i = 0
'                For Each oColumn In oIdx.ListIndexedColumns
'                    sBuf = GetIDXFldName(oColumn.Name)
'                    If Len(sBuf) Then
'                        oObj.LoadFld sBuf, i
'                        i = i + 1
'                    Else
'                        bOrphan = True
'                        Exit For
'                    End If
'                Next
'                oObj.oAttrib() = oIdx.Type
'                oObj.oFileGroup() = oIdx.FileGroup
'                oObj.oFillFactor() = oIdx.FillFactor
'                oObj.idxNoRecompute() = oIdx.NoRecompute()
'                If Not bOrphan Then oCol.Add oObj
'            End If
'        Next
'    ElseIf iType = db_key Then
'
'        For Each oKey In oTable.Keys
'            If (oKey.Type And SQLDMOKey_Foreign) = SQLDMOKey_Foreign Then
'                bOrphan = False
'                Set oObj = New cIDX
'
'                oObj.oName() = oKey.Name
'                oObj.relTable() = oTable.Name
'                oObj.oAttrib() = oKey.Type
'                oObj.relReferencedTable() = oKey.ReferencedTable
'                oObj.oType() = iType
'                oObj.oChecked() = oKey.Checked
'                oObj.oExcludeReplication() = oKey.ExcludeReplication
'                oObj.oFillFactor() = oKey.FillFactor
'
'                For i = 1 To oKey.KeyColumns.Count
'                    sBuf = GetIDXFldName(oKey.KeyColumns(i))
'                    If Len(sBuf) Then
'                        oObj.LoadFld sBuf, i - 1
'                    Else
'                        bOrphan = True
'                        Exit For
'                    End If
'                Next
'                If Not bOrphan Then
'                    For i = 1 To oKey.ReferencedColumns.Count
'                        oObj.LoadFldEx oKey.ReferencedColumns(i), i - 1
'                    Next
'                    oCol.Add oObj
'                End If
'            End If
'        Next
'        'Set oQry = oTable.EnumReferencingTables
'        Set oQry = oTable.EnumReferencingKeys
'        If Not oQry Is Nothing Then
'            vVar = Qry2Var(oQry)
'            If IsArray(vVar) Then
'                iColV = UBound(vVar, 1)
'                iRowV = UBound(vVar, 2)
'
'                For iRl = 0 To iRowV
'                    If vVar(2, iRl) = True Then
'                        sObjSpec = "External Table: " & vVar(0, iRl)
'                        On Local Error Resume Next
'                        Set oRefTB = oDB.Tables(vVar(0, iRl))
'                        lErr = Err.Number
'                        sErr = Err.Description
'                        On Local Error GoTo 0
'
'                        If lErr = 0 Then
'                            sObjSpec = sObjSpec & " - " & "External Key: " & vVar(1, iRl)
'                            On Local Error Resume Next
'                            Set oKey = oRefTB.Keys(vVar(1, iRl))
'                            lErr = Err.Number
'                            sErr = Err.Description
'                            On Local Error GoTo 0
'
'                            If lErr = 0 Then
'                                If (oKey.Type And SQLDMOKey_Foreign) = SQLDMOKey_Foreign Then
'                                    bOrphan = False
'                                    Set oObj = New cIDX
'
'                                    oObj.oName() = oKey.Name
'                                    oObj.relTable() = oRefTB.Name
'                                    oObj.oAttrib() = oKey.Type
'                                    oObj.relReferencedTable() = oKey.ReferencedTable
'                                    oObj.oType() = iType
'                                    oObj.oChecked() = oKey.Checked
'                                    oObj.oExcludeReplication() = oKey.ExcludeReplication
'                                    oObj.oFillFactor() = oKey.FillFactor
'
'                                    For i = 1 To oKey.KeyColumns.Count
'                                        oObj.LoadFld oKey.KeyColumns(i), i - 1
'                                    Next
'                                    For i = 1 To oKey.ReferencedColumns.Count
'                                        sBuf = GetIDXFldName(oKey.ReferencedColumns(i))
'                                        If Len(sBuf) Then
'                                            oObj.LoadFldEx sBuf, i - 1
'                                        Else
'                                            bOrphan = True
'                                            Exit For
'                                        End If
'                                    Next
'                                    If Not bOrphan Then oCol.Add oObj
'                                End If
'                            End If
'                        End If
'                    End If
'                    If lErr <> 0 Then
'                        Debug.Print sErr
'                        Print2File sErrFile, sObjSpec & vbLf & "Error: " & lErr & " - " & sErr
'                        Exit For
'                    End If
'
'                Next
'            End If
'        End If
'        'Debug.Print oTBOld.EnumReferencingKeys
'
'    ElseIf iType = db_check Then
'        For Each oCheck In oTable.Checks
'            Set oObj = New cIDX
'            oObj.oName() = oCheck.Name
'            oObj.oType() = iType
'            oObj.chkCheckText() = oCheck.Text
'            oObj.oChecked() = oCheck.Checked
'            oObj.oExcludeReplication() = oCheck.ExcludeReplication
'            oCol.Add oObj
'        Next
'    End If
    
    Set oColumn = Nothing
    Set oCheck = Nothing
    Set oIdx = Nothing
    Set oKey = Nothing
    'Set oList = Nothing
    Set oObj = Nothing
    Set oQry = Nothing
    Set oRefTB = Nothing
    
'    Set LoadCollIDX = oCol

End Function


Private Function GetIDXFldName(ByVal sInFld As String) As String
Dim i As Integer, iFldPos As Integer
Dim sFld As String
    
    sInFld = UCase$(sInFld)
    For i = 1 To colTBBase.Count
        If UCase$(colTBBase.Item(i).oName()) = sInFld Then
            iFldPos = i
            Exit For
        End If
    Next
    If i <= colTBBase.Count Then
        For i = 1 To colTB.Count
            If colTB.Item(i).Point2() = iFldPos Then
                sFld = colTB.Item(i).oName()
                Exit For
            End If
        Next
    End If
    GetIDXFldName = sFld
    
End Function


Private Function ErrCreateOBJ(oDB As SQLDMO.Database, ByVal sErrFile As String, oTB As SQLDMO.Table, oCol As Collection, ByVal iType As idxType) As Long

Dim lErr As Long, sErr As String
Dim oIdx As SQLDMO.Index
Dim oKey As SQLDMO.Key
Dim oCheck As SQLDMO.Check
Dim oObj As cIDX
Dim bKey As Boolean
Dim oRelTB As SQLDMO.Table, sTBName As String

Dim i As Integer, Y As Integer
Dim sBuf As String, sColumn As String
Dim sObjSpec
Dim lType As Long
        
    Select Case iType
        Case db_idx
            For i = 1 To oCol.Count
                bKey = False
                Set oObj = oCol.Item(i)
                With oObj
                    lType = .oAttrib()
                    If ((lType And SQLDMOIndex_DRIPrimaryKey) = SQLDMOIndex_DRIPrimaryKey) Or ((lType And SQLDMOIndex_DRIUniqueKey) = SQLDMOIndex_DRIUniqueKey) Then
                        bKey = True
                        Set oKey = New SQLDMO.Key
                        oKey.Name = .oName()
                        sObjSpec = "Key: " & .oName()

                        If (lType And SQLDMOIndex_DRIPrimaryKey) = SQLDMOIndex_DRIPrimaryKey Then
                            oKey.Type = SQLDMOKey_Primary
                        ElseIf (lType And SQLDMOKey_Unique) = SQLDMOKey_Unique Then
                            oKey.Type = SQLDMOKey_Unique
                        End If
                                                
                        oKey.FileGroup = .oFileGroup()
                        oKey.FillFactor = .oFillFactor()
                        If (lType And SQLDMOIndex_Clustered) = SQLDMOIndex_Clustered Then oKey.Clustered = True
                        For Y = 0 To .oFldCount()
                            sBuf = Trim$(.GetFld(Y))
                            If Len(sBuf) <> 0 Then oKey.KeyColumns.Add sBuf
                        Next
                    Else
                        sColumn = ""
                        For Y = 0 To .oFldCount()
                            sBuf = Trim$(.GetFld(Y))
                            If Len(sBuf) <> 0 Then
                                sColumn = sColumn & IIf(Len(sColumn) <> 0, "," & sBuf, sBuf)
                            End If
                        Next
                
                        If Len(sColumn) <> 0 Then
                            Set oIdx = New SQLDMO.Index
                            If (lType And SQLDMOIndex_Clustered) = SQLDMOIndex_Clustered Then oIdx.Type = SQLDMOIndex_Clustered
                            If (lType And SQLDMOIndex_Unique) = SQLDMOIndex_Unique Then oIdx.Type = oIdx.Type Or SQLDMOIndex_Unique
                            If (lType And SQLDMOIndex_IgnoreDupKey) = SQLDMOIndex_IgnoreDupKey Then oIdx.Type = oIdx.Type Or SQLDMOIndex_IgnoreDupKey
                            If (lType And SQLDMOIndex_PadIndex) = SQLDMOIndex_PadIndex Then oIdx.Type = oIdx.Type Or SQLDMOIndex_PadIndex
                            If (lType And SQLDMOIndex_Default) = SQLDMOIndex_Default Then oIdx.Type = oIdx.Type Or SQLDMOIndex_Default
                            oIdx.Name = .oName()
                            sObjSpec = "Index: " & .oName()
                            
                            oIdx.IndexedColumns = sColumn
                            oIdx.FileGroup = .oFileGroup()
                            oIdx.NoRecompute = .idxNoRecompute()
                            oIdx.FillFactor = .oFillFactor()
                        End If
                        
                    End If
                End With
                On Local Error Resume Next
                If bKey Then
                    oTB.Keys.Add oKey
                Else
                    oTB.Indexes.Add oIdx
                End If
                lErr = Err.Number
                sErr = Err.Description
                On Local Error GoTo 0
                                
                If lErr <> 0 Then
                    Print2File sErrFile, sObjSpec & vbLf & "Error: " & lErr & " - " & sErr
                    Exit For
                End If
            Next
        Case db_key
            For i = 1 To oCol.Count
                Set oObj = oCol.Item(i)
                
                With oObj
                    Set oKey = New SQLDMO.Key
                    If oObj.relTable() <> sTBName Then
                        Set oRelTB = oDB.Tables(oObj.relTable())
                    End If
                    oKey.Name = .oName()
                    sObjSpec = "ForeignKey: " & .oName()
                    oKey.Type = SQLDMOKey_Foreign
                    oKey.ReferencedTable = .relReferencedTable()
                    For Y = 0 To .oFldCount()
                        sBuf = Trim$(.GetFld(Y))
                        If Len(sBuf) <> 0 Then oKey.KeyColumns.Add sBuf
                    Next
                    oKey.ExcludeReplication = .oExcludeReplication()
                    oKey.FileGroup = .oFileGroup()
                    oKey.FillFactor = .oFillFactor()
                    
                    For Y = 0 To .oFldCountEx()
                        sBuf = Trim$(.GetFldEx(Y))
                        If Len(sBuf) <> 0 Then oKey.ReferencedColumns.Add sBuf
                    Next
            
                End With
                On Local Error Resume Next
                oRelTB.Keys.Add oKey
                lErr = Err.Number
                sErr = Err.Description
                On Local Error GoTo 0
                If lErr <> 0 Then
                    Print2File sErrFile, sObjSpec & vbLf & "Error: " & lErr & " - " & sErr
                    Exit For
                End If
            Next
        Case db_check
            For i = 1 To oCol.Count
                Set oObj = oCol.Item(i)
                With oObj
                    Set oCheck = New SQLDMO.Check
                    oCheck.Name = .oName()
                    sObjSpec = "Check: " & .oName()
                    oCheck.Text = .chkCheckText()
                    oCheck.ExcludeReplication = .oExcludeReplication()
                End With
                On Local Error Resume Next
                oTB.Checks.Add oCheck
                lErr = Err.Number
                sErr = Err.Description
                On Local Error GoTo 0
                If lErr <> 0 Then
                    Print2File sErrFile, sObjSpec & vbLf & "Error: " & lErr & " - " & sErr
                    Exit For
                End If
            Next
    End Select
    
    Set oCheck = Nothing
    Set oIdx = Nothing
    Set oKey = Nothing
    Set oObj = Nothing
    Set oRelTB = Nothing
    
    ErrCreateOBJ = lErr
    
End Function


Private Sub Print2File(ByVal sFile As String, ByVal sMsg As String)

Dim iFile As Integer
    
    If Len(sFile) Then
        iFile = FreeFile
    
        On Local Error Resume Next
        Open sFile For Append As iFile
        Print #iFile, sMsg
        On Local Error GoTo 0
        Close iFile
    End If
    'Debug.Print sMsg
End Sub


Private Sub SaveTbl()
    
Dim obj As cRow
Dim oTB As SQLDMO.Table
Dim oTBOld As SQLDMO.Table
Dim oDB As SQLDMO.Database
Dim oNewCol As SQLDMO.Column

Dim lErr As Long, sErr As String
Dim iWork As Integer, i As Integer
Dim iOri As Integer
Dim bTran As Boolean
Dim bModif As Boolean

Dim sNewTBName As String
Dim sSqlFrom As String
Dim sSqlIn As String
Dim sSQL As String
Dim sFieldOut As String, bExport As Boolean
Dim sBuf As String
Dim sErrFile As String

Dim oQry As SQLDMO.QueryResults
Dim oOList As SQLDMO.SQLObjectList
'Dim o2List As SQLDMO.SQLObjectList
Dim oPerm As SQLDMO.Permission

Dim colPriv As New Collection
Dim colIDX As New Collection
Dim colKey As New Collection
Dim colCheck As New Collection
Dim colTri As New Collection
                
MsgBox "SaveTbl"
    
'    Screen.MousePointer = vbHourglass
'
'    iWork = colTB.Count
'    iOri = colTBBase.Count
'
'    For i = 1 To iOri
'        If Not bModif Then bModif = colTBBase.Item(i).oStatus() = Delete
'        If bModif Then Exit For
'    Next
'
'    If Not bModif Then
'        bModif = iWork <> iOri
'        If Not bModif Then
'            For i = 1 To iWork
'                If Not bModif Then bModif = colTB.Item(i).oStatus() <> NoVar
'                If bModif Then Exit For
'            Next
'        End If
'    End If
'
'    If mbNewTbl And bModif Then
'        If iWork = 1 Then bModif = Trim$(colTB.Item(i).oName()) <> ""
'    End If
'
'    If bModif Then
'
'        sStuff = Replace(sStuff, "[", "")
'        sStuff = Replace(sStuff, "]", "")
'
'        sErrFile = GetTmpFile("err")
'        On Local Error Resume Next
'        Set oDB = objServer.Databases(sDBName)
'        lErr = Err.Number
'        sErr = Err.Description
'        On Local Error GoTo 0
'        If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'
'        If lErr = 0 Then
'
'            If mbNewTbl Then
'                sNewTBName = sStuff
'            Else
'                sNewTBName = "myTmp_" & sStuff
'            End If
'
'            Set oTB = New SQLDMO.Table
'            oTB.Name = sNewTBName
'            oTB.FileGroup = "PRIMARY"
'
'            If Not mbNewTbl Then
'
'                On Local Error Resume Next
'                Set oTBOld = oDB.Tables("[" & sStuff & "]")
'                lErr = Err.Number
'                sErr = Err.Description
'                On Local Error GoTo 0
'                If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'
'
'                If lErr = 0 Then
'                    Set colTri = ScriptTriggers(oDB, oTBOld)
'
'                    Set colIDX = LoadCollIDX(oDB, oTBOld, db_idx)
'                    Set colKey = LoadCollIDX(oDB, oTBOld, db_key, sErrFile)
'                    Set colCheck = LoadCollIDX(oDB, oTBOld, db_check)
'
'                    Set oOList = oTBOld.ListPermissions
'                    'Debug.Print oOList.Count
'
'                    For Each oPerm In oOList
'                        'Debug.Print oPerm.Grantee
'                        sSql = IIf(oPerm.Granted, "GRANT", "DENY") & " " & oPerm.PrivilegeTypeName & " ON dbo." & oPerm.ObjectName & " TO " & oPerm.Grantee & IIf(oPerm.Granted, " AS " & oPerm.ObjectOwner, "")
'                        'Debug.Print oPerm.Granted
'
'                        'Debug.Print oPerm.ObjectTypeName
'                        'Debug.Print oPerm.PrivilegeTypeName
'                        'Debug.Print oPerm.PrivilegeType
'                        'Debug.Print oPerm.ObjectOwner
'                        'Debug.Print oPerm.ObjectName
'                        colPriv.Add sSql
'
'    '                    Set o2List = oPerm.ListPrivilegeColumns
'    '                    For i = 1 To o2List.Count
'    '                        Debug.Print o2List.Item(i)
'    '                    Next
'
'                    Next
'                End If
'            End If
'            If lErr = 0 Then
'                objServer.BeginTransaction
'                bTran = True
'
'                With oTB
'                    For i = 1 To iWork
'                        Set obj = colTB.Item(i)
'                        Set oNewCol = New SQLDMO.Column
'                        If Len(obj.oName()) Then
'                            oNewCol.Name = obj.oName()
'
'                            If Not obj.IsUDT Then
'                                oNewCol.Datatype = obj.oType()
'                                sBuf = obj.oDefault()
'
'                                If Left$(sBuf, 2) = "('" Then sBuf = Mid$(sBuf, 3)
'                                If Right$(sBuf, 2) = "')" Then sBuf = Left$(sBuf, Len(sBuf) - 2)
'
'                                If Left$(sBuf, 1) = "(" Then sBuf = Mid$(sBuf, 2)
'                                If Right$(sBuf, 1) = ")" Then sBuf = Left$(sBuf, Len(sBuf) - 1)
'                                oNewCol.DRIDefault.Text = IIf(obj.isOSizeble(), SqlFinalS(ApiciSQL(sBuf)), sBuf)
'
'                            Else
'                                oNewCol.Datatype = obj.UdtName()
'                            End If
'                            oNewCol.AllowNulls = obj.oNull()
'                            If obj.isONumeric() Then
'                                oNewCol.Identity = obj.oIdentity()
'                                oNewCol.IdentitySeed = obj.oIDInit()
'                                oNewCol.IdentityIncrement = obj.oIDInc()
'                                oNewCol.NumericPrecision = obj.oPrecision()
'                                oNewCol.NumericScale = obj.oScale()
'                            End If
'                            If obj.isOSizeble() Then oNewCol.Length = obj.oSize()
'                            If obj.IsComputed() Then
'                                oNewCol.IsComputed = True
'                                oNewCol.ComputedText = obj.ComputedText()
'                            End If
'
'                            On Local Error Resume Next
'                            oTB.Columns.Add oNewCol
'                            lErr = Err.Number
'                            sErr = Err.Description
'                            On Local Error GoTo 0
'                            If lErr <> 0 Then
'                                Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                                Exit For
'                            End If
'                        End If
'                    Next
'                End With
'            End If
'        End If
'        If lErr = 0 Then
'            On Local Error Resume Next
'            Debug.Print oTB.GenerateSQL(oDB)
'            oDB.Tables.Add oTB
'            lErr = Err.Number
'            sErr = Err.Description
'            On Local Error GoTo 0
'            If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'        End If
'
'        If lErr = 0 Then
'            sSqlFrom = ""
'            sSqlIn = ""
'
'            'If bRegen Then
'            If Not mbNewTbl Then
'                For i = 1 To iOri
'
'                    sFieldOut = GetFldName(i) 'colTBBase.Item(i).oName())
'                    If Len(sFieldOut) Then
'                        bExport = True
'                        If Len(sSqlFrom) Then sSqlFrom = sSqlFrom & ","
'                        If Len(sSqlIn) Then sSqlIn = sSqlIn & ","
'                        sSqlIn = sSqlIn & "[" & sFieldOut & "]"
'                        sSqlFrom = sSqlFrom & "[" & colTBBase.Item(i).oName() & "]"
'                    End If
'                Next
'                Debug.Print sSqlFrom
'                Debug.Print sSqlIn
'                If bExport Then
'                    sSqlIn = "SET TRANSACTION ISOLATION LEVEL SERIALIZABLE" & vbCrLf _
'                        & "IF EXISTS (SELECT * FROM dbo.[" & sStuff & "])" & vbCrLf & "EXEC('INSERT INTO dbo.[" & sNewTBName & "] (" & sSqlIn & ") "
'
'                    sSqlFrom = "SELECT " & sSqlFrom & " FROM dbo.[" & sStuff & "] TABLOCKX')"
'
'                    sSql = sSqlIn & vbCrLf & sSqlFrom
'
'                    Debug.Print sSql
'                    On Local Error Resume Next
'                    oDB.ExecuteImmediate sSql, SQLDMOExec_QI_ON
'                    lErr = Err.Number
'                    sErr = Err.Description
'                    Debug.Print Err.Description
'                    On Local Error GoTo 0
'                    If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                End If
'
'                If lErr = 0 And Not mbNewTbl Then
'                    For i = 1 To colKey.Count
'                        On Local Error Resume Next
'                        oDB.Tables(colKey(i).relTable()).Keys.Remove colKey(i).oName()
'                        'oTBOld.Keys.Remove colKey(i).oName()
'                        lErr = Err.Number
'                        sErr = Err.Description
'                        Debug.Print Err.Description
'                        On Local Error GoTo 0
'                        If lErr <> 0 Then
'                            Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                            Exit For
'                        End If
'                    Next
'                    'If colKey.Count Then oTB.Keys.Refresh True
'                End If
'
'                If lErr = 0 Then
'                    On Local Error Resume Next
'                    oDB.Tables.Remove "[" & sStuff & "]"
'                    lErr = Err.Number
'                    If lErr = 0 Then
'                        oTB.Name = sStuff
'                        Debug.Print Err.Description
'                        lErr = Err.Number
'                    End If
'                    sErr = Err.Description
'                    On Local Error GoTo 0
'                    If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                End If
'                If lErr = 0 And bExport Then
'                    For i = 1 To colTri.Count
'                        sSql = GetTmpFile(colTri.Item(i))
'                        If Len(sSql) Then
'                            On Local Error Resume Next
'                            oDB.ExecuteImmediate sSql, SQLDMOExec_QI_ON
'                            lErr = Err.Number
'                            sErr = Err.Description
'                            Debug.Print Err.Description
'                            On Local Error GoTo 0
'                        End If
'                        If lErr <> 0 Then
'                            Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                            Exit For
'                        End If
'                    Next
'                    If lErr = 0 Then lErr = ErrCreateOBJ(oDB, sErrFile, oTB, colIDX, db_idx)
'                    If lErr = 0 Then lErr = ErrCreateOBJ(oDB, sErrFile, oTB, colCheck, db_check)
'                    If lErr = 0 Then lErr = ErrCreateOBJ(oDB, sErrFile, oTB, colKey, db_key)
'
'                    If lErr = 0 Then
'                        sSql = ""
'                        For i = 1 To colPriv.Count
'                            If Len(sSql) Then sSql = sSql & vbCrLf
'                            sSql = sSql & colPriv.Item(i)
'                        Next
'                        Debug.Print sSql
'
'                        If Len(sSql) Then sSql = sSql & vbCrLf
'                        sSql = sSql & "SET TRANSACTION ISOLATION LEVEL READ COMMITTED"
'                        On Local Error Resume Next
'                        oDB.ExecuteImmediate sSql, SQLDMOExec_QI_ON
'                        lErr = Err.Number
'                        sErr = Err.Description
'                        Debug.Print Err.Description
'                        On Local Error GoTo 0
'                        If lErr <> 0 Then Print2File sErrFile, "Error: " & lErr & " - " & sErr
'                    End If
'                End If
'            End If
'        End If
'
'    End If
'
'    For i = 1 To colTri.Count
'        Call DeleteFile(colTri.Item(i))
'    Next
'
'    Set obj = Nothing
'    Set oQry = Nothing
'    Set oOList = Nothing
'    'set o2List = Nothing
'    Set oPerm = Nothing
'    Set colPriv = Nothing
'    Set colIDX = Nothing
'    Set colKey = Nothing
'    Set colCheck = Nothing
'    Set colTri = Nothing
'
'    Set oNewCol = Nothing
'    Set oTBOld = Nothing
'    Set oTB = Nothing
'    Set oDB = Nothing
'
'    Screen.MousePointer = vbDefault
'    If bModif Then
'        sStuff = "[" & sStuff & "]"
'
'        If lErr <> 0 Then
'            lErr = 0
'            On Local Error Resume Next
'            If bTran Then objServer.RollbackTransaction
'            lErr = Err.Number
'            sErr = Err.Description
'            On Local Error GoTo 0
'            If lErr <> 0 Then Print2File sErrFile, ZLoadResString(90 + mgMulti) & vbLf & "Error: " & lErr & " - " & sErr
'            Beep
'            fResult.tRes.Text = ZLoadResString(IIf(mbNewTbl, 260, 261) + mgMulti) & " '" & sStuff & "'" & vbCrLf & GetTmpFile(sErrFile)
'            fResult.Action = act_Null
'            fResult.Caption = ZLoadResString(99 + mgMulti) & sStuff
'            Screen.MousePointer = vbDefault
'            fResult.Show vbModal, Me
'
'
'            'MsgBox "Error :" & lErr & vbLf & sErr, vbInformation Or vbOKOnly, ZLoadResString(IIf(mbNewTbl, 260, 261) + mgMulti) & " '" & sStuff & "'"
'        Else
'            objServer.CommitTransaction
'            objServer.Databases(sDBName).Tables.Refresh True
'            mbNewTbl = False
'            bDirty = False
'            LoadTbl
'
'        End If
'    End If
'    Call DeleteFile(sErrFile)
    
End Sub

