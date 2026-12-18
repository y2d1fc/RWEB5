VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmTargetAddEdit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Edit Targets"
   ClientHeight    =   6750
   ClientLeft      =   2940
   ClientTop       =   1290
   ClientWidth     =   5340
   ControlBox      =   0   'False
   HelpContextID   =   47
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6750
   ScaleWidth      =   5340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdTargetPoly 
      Caption         =   "Target Polygon..."
      Height          =   375
      Left            =   240
      TabIndex        =   18
      Top             =   6180
      Width           =   1575
   End
   Begin VB.Frame Frame3 
      Caption         =   "Target Geographical Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   240
      TabIndex        =   26
      Top             =   3030
      Width           =   4815
      Begin VB.TextBox txtLongitude 
         Height          =   315
         Index           =   2
         Left            =   2940
         MaxLength       =   25
         TabIndex        =   12
         Top             =   720
         Width           =   825
      End
      Begin VB.TextBox txtLatitude 
         Height          =   315
         Index           =   2
         Left            =   2940
         MaxLength       =   25
         TabIndex        =   8
         Top             =   360
         Width           =   825
      End
      Begin VB.TextBox txtLongitude 
         Height          =   315
         Index           =   1
         Left            =   2400
         MaxLength       =   25
         TabIndex        =   11
         Top             =   720
         Width           =   435
      End
      Begin VB.TextBox txtLatitude 
         Height          =   315
         Index           =   1
         Left            =   2400
         MaxLength       =   25
         TabIndex        =   7
         Top             =   360
         Width           =   435
      End
      Begin VB.TextBox txtSeismicReference 
         Height          =   315
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   17
         Top             =   2520
         Width           =   2565
      End
      Begin VB.TextBox txtIntersectNorthing 
         Height          =   315
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   16
         Top             =   2160
         Width           =   2565
      End
      Begin VB.TextBox txtIntersectEasting 
         Height          =   315
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   15
         Top             =   1800
         Width           =   2565
      End
      Begin VB.TextBox txtNorthing 
         Height          =   315
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   14
         Top             =   1440
         Width           =   2565
      End
      Begin VB.TextBox txtEasting 
         Height          =   315
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   13
         Top             =   1080
         Width           =   2565
      End
      Begin VB.TextBox txtLatitude 
         Height          =   315
         Index           =   0
         Left            =   1800
         MaxLength       =   25
         TabIndex        =   6
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtLongitude 
         Height          =   315
         Index           =   0
         Left            =   1800
         MaxLength       =   25
         TabIndex        =   10
         Top             =   720
         Width           =   495
      End
      Begin VB.ComboBox cboMeri 
         Height          =   315
         Left            =   3840
         TabIndex        =   36
         Top             =   720
         Width           =   525
      End
      Begin VB.ComboBox cboHemi 
         Height          =   315
         Left            =   3840
         TabIndex        =   9
         Top             =   360
         Width           =   525
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Longitude"
         Height          =   375
         Left            =   60
         TabIndex        =   48
         Top             =   780
         Width           =   1635
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Latitude"
         Height          =   375
         Left            =   60
         TabIndex        =   47
         Top             =   420
         Width           =   1635
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Easting (x)"
         Height          =   375
         Left            =   60
         TabIndex        =   46
         Top             =   1140
         Width           =   1635
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Northing (x)"
         Height          =   375
         Left            =   60
         TabIndex        =   45
         Top             =   1500
         Width           =   1635
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Intersect Easting (x)"
         Height          =   375
         Left            =   60
         TabIndex        =   44
         Top             =   1860
         Width           =   1635
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Caption         =   "Intersect Northing (x)"
         Height          =   255
         Left            =   60
         TabIndex        =   43
         Top             =   2220
         Width           =   1635
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Caption         =   "Seismic Reference"
         Height          =   255
         Left            =   60
         TabIndex        =   42
         Top             =   2580
         Width           =   1635
      End
      Begin VB.Label lblLong_Sec 
         Caption         =   """"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   4410
         TabIndex        =   35
         Top             =   780
         Width           =   225
      End
      Begin VB.Label lblLat_Sec 
         Caption         =   """"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   4410
         TabIndex        =   34
         Top             =   420
         Width           =   225
      End
      Begin VB.Label lblLong_Min 
         Caption         =   "'"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   33
         Top             =   780
         Width           =   225
      End
      Begin VB.Label lblLat_Min 
         Caption         =   "'"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   32
         Top             =   420
         Width           =   225
      End
      Begin VB.Label lblLong_Deg 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2310
         TabIndex        =   31
         Top             =   780
         Width           =   225
      End
      Begin VB.Label lblLat_Deg 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2310
         TabIndex        =   30
         Top             =   420
         Width           =   225
      End
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3960
      TabIndex        =   20
      Top             =   6180
      Width           =   1095
   End
   Begin VB.CommandButton btnAction 
      Caption         =   "&Add"
      Height          =   375
      Left            =   2670
      TabIndex        =   19
      Top             =   6180
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Target Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2835
      Left            =   240
      TabIndex        =   21
      Top             =   120
      Width           =   4815
      Begin VB.PictureBox Frame1Pic 
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   2010
         ScaleHeight     =   315
         ScaleWidth      =   2265
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   2430
         Width           =   2265
         Begin VB.OptionButton optDeviated 
            Caption         =   "Deviated"
            Height          =   255
            Left            =   1080
            TabIndex        =   40
            Top             =   0
            Width           =   1095
         End
         Begin VB.OptionButton optVertical 
            Caption         =   "Vertical"
            Height          =   255
            Left            =   0
            TabIndex        =   39
            Top             =   0
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.TextBox txtTargetMD 
         Height          =   315
         Left            =   1800
         TabIndex        =   5
         Top             =   2040
         Width           =   2535
      End
      Begin VB.TextBox txtTarget_Name 
         Height          =   315
         Left            =   1800
         MaxLength       =   25
         TabIndex        =   0
         Top             =   240
         Width           =   2535
      End
      Begin VB.TextBox txtTargetTVD 
         Height          =   315
         Left            =   1800
         TabIndex        =   4
         Top             =   1680
         Width           =   2535
      End
      Begin VB.TextBox txtTolerance 
         Height          =   315
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   3
         Top             =   1320
         Width           =   2535
      End
      Begin VB.TextBox txtAngle 
         Height          =   315
         Left            =   1800
         MaxLength       =   15
         TabIndex        =   1
         Top             =   600
         Width           =   2535
      End
      Begin VB.ComboBox cboGeometry 
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Top             =   960
         Width           =   2535
      End
      Begin MSComctlLib.Toolbar tbrInterpolateTargetDepth 
         Height          =   390
         Left            =   4380
         TabIndex        =   41
         Top             =   1650
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   688
         ButtonWidth     =   609
         ButtonHeight    =   582
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.ToolTipText     =   "Interpolate Depth"
            EndProperty
         EndProperty
      End
      Begin VB.Label lblTarget_md 
         Alignment       =   1  'Right Justify
         Caption         =   "Target MD"
         Height          =   255
         Left            =   90
         TabIndex        =   37
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Name"
         Height          =   195
         Left            =   90
         TabIndex        =   29
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label lblTarget_tvd 
         Alignment       =   1  'Right Justify
         Caption         =   "Target TVD"
         Height          =   255
         Left            =   90
         TabIndex        =   28
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Well Path to Target"
         Height          =   375
         Left            =   90
         TabIndex        =   27
         Top             =   2430
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Tolerance"
         Height          =   255
         Left            =   90
         TabIndex        =   25
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Target Geometry"
         Height          =   375
         Left            =   90
         TabIndex        =   24
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Intersection Angle"
         Height          =   375
         Left            =   90
         TabIndex        =   23
         Top             =   660
         Width           =   1575
      End
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Well :"
      Height          =   375
      Left            =   360
      TabIndex        =   22
      Top             =   1320
      Width           =   495
   End
End
Attribute VB_Name = "frmTargetAddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public Retval As Integer
Public sType As String
Public sAngle As Variant
Public sGeometry As Variant             '1=circle, 2=polygon
Public sTargetTVD As Variant
Public sTargetMD As Variant
Public sTolerance As Variant
Public sLat_Deg As Variant
Public sLat_Min As Variant
Public sLat_Sec As Variant
Public sLong_Deg As Variant
Public sLong_Min As Variant
Public sLong_Sec As Variant
Public sEasting As Variant
Public sNorthing As Variant
Public sIntersectEasting As Variant
Public sIntersectNorthing As Variant
Public sSeismicReference As String
Public sWTAuto As String                'foreign key to pass to polygon edit form
Public sTarget_Name As String
Public bNewTarget As Boolean
Public bCheckPoly As Boolean            'set to true if edit polygon form opened


Public Sub InitialiseAdd()
    
    On Error Resume Next
    
    ' We're adding a new Target
    Retval = ok
    btnAction.Caption = "&Add"
    frmTargetAddEdit.Caption = "Add Target"
    
    ' Display the initial information on the form
    optVertical.Value = True
    optDeviated.Value = False
    txtAngle.Text = ""
  ' txtGeometry.Text = ""
    cboGeometry.ListIndex = -1
    If cboGeometry.ListCount > 0 Then
      cboGeometry.ListIndex = 0
    End If
    cmdTargetPoly.Enabled = False
    txtTargetTVD = ""
    txtTargetMD = ""
    txtTolerance.Text = ""
    txtLatitude(0).Text = ""
    txtLatitude(1).Text = ""
    txtLatitude(2).Text = ""
    txtLongitude(0).Text = ""
    txtLongitude(1).Text = ""
    txtLongitude(2).Text = ""
    txtEasting.Text = ""
    txtNorthing.Text = ""
    txtIntersectEasting.Text = ""
    txtIntersectNorthing.Text = ""
    txtSeismicReference.Text = ""
    txtTarget_Name.Text = ""
    
    bNewTarget = True               'target polygon was created.
    ControlsChanged Me, True
    
End Sub


Public Sub InitialiseEdit()
Dim i As Long

    On Error Resume Next
    ' We're editing an existing Target
    Retval = ok
    btnAction.Caption = "&OK"
    frmTargetAddEdit.Caption = "Edit Existing Target"
    
    ' Display the initial information on the form
    If UCase(sType) = "V" Then
        optVertical.Value = True
        optDeviated.Value = False
    Else
        optVertical.Value = False
        optDeviated.Value = True
    End If
    
    txtAngle.Text = IIf(IsNull(sAngle), "", Format(sAngle, "0"))
    
   'txtGeometry.Text = sGeometry
    If Not IsNull(sGeometry) Then
      For i = 0 To cboGeometry.ListCount - 1
        'If cboGeometry.Column(0, i) = sGeometry Then
        'If cboGeometry.List(i) = sGeometry Then
        If cboGeometry.ItemData(i) = val(sGeometry) Then
           cboGeometry.ListIndex = i
           Exit For
        End If
      Next
    End If
    
'    If Not cboGeometry = "" Then
'        cmdTargetPoly.Enabled = (cboGeometry.ItemData(cboGeometry.ListIndex) = 2)
'    Else
'        cmdTargetPoly.Enabled = False
'    End If
    
    txtTargetTVD = IIf(IsNull(sTargetTVD), "", Format(sTargetTVD, "0.00"))
    txtTargetMD = IIf(IsNull(sTargetMD), "", Format(sTargetMD, "0.00"))
    txtTolerance.Text = IIf(IsNull(sTolerance), "", Format(sTolerance, "0"))
    
    If IsNull(sLat_Deg) Then
      txtLatitude(0).Text = ""
      cboHemi.ListIndex = -1
    Else
      txtLatitude(0).Text = Format(Abs(sLat_Deg), "0")
      cboHemi.ListIndex = IIf(sLat_Deg < 0, 1, 0)
    End If
    
    txtLatitude(1).Text = IIf(IsNull(sLat_Min), "", Format(sLat_Min, "0"))
    txtLatitude(2).Text = IIf(IsNull(sLat_Sec), "", Format(sLat_Sec, "0.00000"))
    
    If IsNull(sLong_Deg) Then
      txtLongitude(0).Text = ""
      cboMeri.ListIndex = -1
    Else
      txtLongitude(0).Text = Format(Abs(sLong_Deg), "0")
      cboMeri.ListIndex = IIf(sLong_Deg < 0, 1, 0)
    End If
    
    txtLongitude(1).Text = IIf(IsNull(sLong_Min), "", Format(sLong_Min, "0"))
    txtLongitude(2).Text = IIf(IsNull(sLong_Sec), "", Format(sLong_Sec, "0.00000"))
    
    txtEasting.Text = IIf(IsNull(sEasting), "", Format(sEasting, "0.000"))
    txtNorthing.Text = IIf(IsNull(sNorthing), "", Format(sNorthing, "0.000"))
    txtIntersectEasting.Text = IIf(IsNull(sIntersectEasting), "", Format(sIntersectEasting, "0.000"))
    txtIntersectNorthing.Text = IIf(IsNull(sIntersectNorthing), "", Format(sIntersectNorthing, "0.000"))
    txtSeismicReference.Text = sSeismicReference
    txtTarget_Name.Text = sTarget_Name
    bNewTarget = False
    ControlsChanged Me, False
        
   LockFormControls Me, "EDITWELL"
   btnCancel.Enabled = True
   
    If Not cboGeometry = "" Then
        cmdTargetPoly.Enabled = (cboGeometry.ItemData(cboGeometry.ListIndex) = 2)
    Else
        cmdTargetPoly.Enabled = False
    End If
   
End Sub


Private Function ValidateTarget() As String
    On Error GoTo err_handler
    
    ' Target Validation goes here
    ValidateTarget = ""
     
    
    ' Mandatory fields
    If Not (Len(Trim(txtTargetTVD)) > 0) Then
        ValidateTarget = "TargetTVD" & VMANDATORY
        Call MoveToTextBox(txtTargetTVD)
            
    ' Double fields contain numeric info only
    ElseIf Not (IsValidDouble(txtTargetTVD)) Then
        ValidateTarget = "TargetTVD" & VNOTDOUBLE
        Call MoveToTextBox(txtTargetTVD)
        
    ElseIf Not (IsValidDouble(txtTargetMD)) Then
        ValidateTarget = "TargetMD" & VNOTDOUBLE
        Call MoveToTextBox(txtTargetMD)
        
    ElseIf Not (IsValidDouble(txtAngle.Text)) Then
        ValidateTarget = "Angle " & VNOTDOUBLE
        Call MoveToTextBox(txtAngle)
        
    ElseIf Not (IsValidDouble(txtEasting.Text)) Then
        ValidateTarget = "Easting" & VNOTDOUBLE
        Call MoveToTextBox(txtEasting)

    ElseIf Not (IsValidDouble(txtNorthing.Text)) Then
        ValidateTarget = "Northing" & VNOTDOUBLE
        Call MoveToTextBox(txtNorthing)
        
    ElseIf Not (IsValidDouble(txtIntersectEasting.Text)) Then
        ValidateTarget = "Intersect_Easting" & VNOTDOUBLE
        Call MoveToTextBox(txtIntersectEasting)
        
    ElseIf Not (IsValidDouble(txtIntersectNorthing.Text)) Then
        ValidateTarget = "Intersect_Northing" & VNOTDOUBLE
        Call MoveToTextBox(txtIntersectNorthing)
    ElseIf Not (Len(Trim(txtTarget_Name)) > 0) Then
        ValidateTarget = "Target Name" & VMANDATORY
        Call MoveToTextBox(txtTarget_Name)
    End If
        
    
exit_sub:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".ValidateTarget"
  Resume exit_sub
  
End Function


Private Sub btnAction_Click()
  
  DoValidate
  
End Sub


Private Sub DoValidate()
  Dim sError As String
  
  On Error GoTo err_handler
    
    ' Validate this information
    sError = ValidateTarget()
    
    If Len(sError) = 0 Then
        ' No validation errors
        If optVertical.Value = True Then
            sType = "V"
        Else
            sType = "D"
        End If
        sAngle = IIf(Len(Trim(txtAngle.Text)) = 0, Null, txtAngle.Text)
        sGeometry = cboGeometry.ItemData(cboGeometry.ListIndex)
        sTargetTVD = IIf(Len(Trim(txtTargetTVD)) = 0, Null, txtTargetTVD)
        sTargetMD = IIf(Len(Trim(txtTargetMD)) = 0, Null, txtTargetMD)
        sTolerance = IIf(Len(Trim(txtTolerance)) = 0, Null, txtTolerance)
        sLat_Deg = IIf(Len(Trim(txtLatitude(0))) = 0, Null, txtLatitude(0))
        If cboHemi.DataChanged Then
         If cboHemi.ListIndex = 1 And Not IsNull(sLat_Deg) Then
           sLat_Deg = -sLat_Deg
         End If
         txtLatitude(0).DataChanged = True
        End If
        sLat_Min = IIf(Len(Trim(txtLatitude(1))) = 0, Null, txtLatitude(1))
        sLat_Sec = IIf(Len(Trim(txtLatitude(2))) = 0, Null, txtLatitude(2))
        
        sLong_Deg = IIf(Len(Trim(txtLongitude(0))) = 0, Null, txtLongitude(0))
        If cboMeri.DataChanged Then
         If cboMeri.ListIndex = 1 And Not IsNull(sLong_Deg) Then
           sLong_Deg = -sLong_Deg
         End If
         txtLongitude(0).DataChanged = True
        End If
        sLong_Min = IIf(Len(Trim(txtLongitude(1))) = 0, Null, txtLongitude(1))
        sLong_Sec = IIf(Len(Trim(txtLongitude(2))) = 0, Null, txtLongitude(2))
        
        sEasting = IIf(Len(Trim(txtEasting.Text)) = 0, Null, txtEasting.Text)
        sNorthing = IIf(Len(Trim(txtNorthing.Text)) = 0, Null, txtNorthing.Text)
        sIntersectEasting = IIf(Len(Trim(txtIntersectEasting.Text)) = 0, Null, txtIntersectEasting.Text)
        sIntersectNorthing = IIf(Len(Trim(txtIntersectNorthing.Text)) = 0, Null, txtIntersectNorthing.Text)
        sSeismicReference = txtSeismicReference.Text
        sTarget_Name = txtTarget_Name
        
      ' Tell the calling function everything is hunky dory
        Retval = ok
        
        'Unload Me
        Me.Hide
                
    Else
        MsgBox (VERRORMSG & sError)
    End If
 
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".DoValidate"
  Resume exit_sub
Resume
End Sub



Private Sub btnCancel_Click()
 
  
  Retval = Cancel
  Unload Me
  'Me.Hide
  
End Sub



Private Sub cboGeometry_Change()
  If Me.Visible Then cboGeometry.DataChanged = True
End Sub

Private Sub cboGeometry_Click()
    If cboGeometry.ListIndex <> -1 Then
        cmdTargetPoly.Enabled = (cboGeometry.ItemData(cboGeometry.ListIndex) = 2)
    Else
        cmdTargetPoly.Enabled = False
    End If
End Sub


Private Sub cboGeometry_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
End Sub


Private Sub cmdTargetPoly_Click()
'
'  Dim savemaxrow As Long
'  Dim savemaxcol As Integer
'
'' preserve grid properties of parent form
'  savemaxrow = MaxRow
'  savemaxcol = MaxCol
'  bCheckPoly = True
'
'  frmEditTargetPoly.Show vbModal
'
'' restore parent grid
'  MaxRow = savemaxrow
'  MaxCol = savemaxcol
'
'

  bCheckPoly = True
  DoValidate
  


exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".cmdTargetPoly_Click"
  Resume exit_sub
      
End Sub

Private Sub Form_Activate()
    txtTarget_Name.SetFocus
End Sub

Private Sub Form_Load()
  
   On Error Resume Next
   FontFormControls Me
   
   tbrInterpolateTargetDepth.ImageList = mdiGeois.imlInterpolate
   tbrInterpolateTargetDepth.Buttons(1).Image = 1
  
  cboGeometry.Clear
  'cboGeometry.AddItem 1, 0
  'cboGeometry.AddItem 2, 1
  'cboGeometry.Column(1, 0) = "Circle"
  'cboGeometry.Column(1, 1) = "Polygon"
  cboGeometry.AddItem "Circle"
  cboGeometry.ItemData(cboGeometry.NewIndex) = 1
  cboGeometry.AddItem "Polygon"
  cboGeometry.ItemData(cboGeometry.NewIndex) = 2
  
  lblLat_Deg.Caption = Chr$(176)    'Chr(vbAlt + 176)
  lblLong_Deg.Caption = Chr$(176)   'Chr(vbAlt + 176)
  
  cboHemi.Clear
  cboHemi.AddItem "N"
  cboHemi.AddItem "S"
   
  cboMeri.Clear
  cboMeri.AddItem "E"
  cboMeri.AddItem "W"
  
  bCheckPoly = False  'set to true if Target Polygon button clicked
  
  Dim cu As UOM
  Set cu = New UOM
  cu.connectionString = cnRweb.connectionString
  cu.Load cu.connectionString, Cur_DisplayUnit
    
  On Error GoTo errunithandler
   
'   'Add YFC 20241123 (Update Satuan di Nothing (Offset X) dan Easting (Offset Y) sesuai setting field units)
'   Label9.Caption = Replace(Label9.Caption, "(x)", "(" & cu.Label("Well_Targets_Table", "Easting") & ")")
'   Label10.Caption = Replace(Label10.Caption, "(x)", "(" & cu.Label("Well_Targets_Table", "Northing") & ")")
'   Label11.Caption = Replace(Label11.Caption, "(x)", "(" & cu.Label("Well_Targets_Table", "Intersect_Easting") & ")")
'   Label12.Caption = Replace(Label12.Caption, "(x)", "(" & cu.Label("Well_Targets_Table", "Intersect_Northing") & ")")

   'Add YFC 20250117 Update Hardcode
   Label9.Caption = Replace(Label9.Caption, "(x)", "(m)")
   Label10.Caption = Replace(Label10.Caption, "(x)", "(m)")
   Label11.Caption = Replace(Label11.Caption, "(x)", "(m)")
   Label12.Caption = Replace(Label12.Caption, "(x)", "(m)")
   
errunithandler:
   Label9.Caption = Replace(Label9.Caption, "(x)", "(m)")
   Label10.Caption = Replace(Label10.Caption, "(x)", "(m)")
   Label11.Caption = Replace(Label11.Caption, "(x)", "(m)")
   Label12.Caption = Replace(Label12.Caption, "(x)", "(m)")
   
   Exit Sub
   
End Sub

Private Sub tbrInterpolateTargetDepth_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim dblMD As Double
Dim oNewPoint As PDSISCALC.cSurveyPoint
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
   DoEvents
   
   If Not IsNumeric(txtTargetMD.Text) Then
      GoTo exit_sub
   End If
   
   dblMD = txtTargetMD.Text
   
   Set oNewPoint = InterpolatePoint(dblMD)
   If Not (oNewPoint Is Nothing) Then
      txtTargetTVD.Text = Format$(oNewPoint.TrueVerticalDepth, "0.00")
   End If
   
exit_sub:
   bInHere = False
End Sub

Private Sub txtAngle_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtAngle, 15)
  End Select
End Sub
Private Sub txtEasting_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtEasting, 15)
  End Select
 
End Sub

Private Sub txtIntersectEasting_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtIntersectEasting, 15)
  End Select
    
End Sub
Private Sub txtIntersectNorthing_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtIntersectNorthing, 15)
  End Select
  
End Sub
Private Sub txtLatitude_KeyPress(index As Integer, KeyAscii As Integer)
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
  End Select
End Sub

Private Sub txtLatitude_Validate(index As Integer, Cancel As Boolean)

  If Len(Trim(txtLatitude(index))) = 0 Then
    Cancel = False
    txtLatitude(index) = ""
    Exit Sub
  End If
    
  If Not IsNumeric(txtLatitude(index)) Then
    MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
    Cancel = True
  Else
    Select Case index
       Case 0
         If Abs(txtLatitude(index)) > 180 Then
           MsgBox "Expected a number between -180 and 180", vbOKOnly, "Input Error"
           Cancel = True
         ElseIf txtLatitude(index) < 0 Then
           txtLatitude(index) = Abs(txtLatitude(index))
           cboHemi.ListIndex = 1
         ElseIf Left(Trim(txtLatitude(index)), 1) = "+" Then
           cboHemi.ListIndex = 0
         End If
       Case 1, 2
         If txtLatitude(index) < 0 Or txtLatitude(index) >= 60 Then
           MsgBox "Expected a value >= 0 and < 60", vbOKOnly, "Input Error"
           Cancel = True
         End If
    End Select
  End If
End Sub



Private Sub txtLongitude_KeyPress(index As Integer, KeyAscii As Integer)
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
  End Select
   
End Sub

Private Sub txtLongitude_Validate(index As Integer, Cancel As Boolean)

  If Len(Trim(txtLongitude(index))) = 0 Then
    txtLongitude(index) = ""
    Cancel = False
    Exit Sub
  End If
  
  If Not IsNumeric(txtLongitude(index)) Then
    MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
    Cancel = True
  Else
    Select Case index
       Case 0
         If Abs(txtLongitude(index)) > 180 Then
            MsgBox "Expected a number between -180 and 180"
            Cancel = True
         ElseIf txtLongitude(index) < 0 Then
             txtLongitude(index) = Abs(txtLongitude(index))
             cboMeri.ListIndex = 1
         ElseIf Left(Trim(txtLongitude(index)), 1) = "+" Then
             cboMeri.ListIndex = 0
         End If
       Case 1, 2
         If txtLongitude(index) < 0 Or txtLongitude(index) >= 60 Then
           MsgBox "Expected a value >= 0 and < 60", vbOKOnly, "Input Error"
           Cancel = True
         End If
    End Select
  End If
End Sub

Private Sub txtNorthing_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtNorthing, 15)
  End Select
    
End Sub
Private Sub txtSeismicReference_KeyPress(KeyAscii As Integer)
  
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtSeismicReference, 50)
  End Select
  
End Sub

Private Sub txtTarget_Name_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtAngle, 25)
  End Select
End Sub


Private Sub txtTargetMD_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtTargetTVD, 50)
  End Select
End Sub

Private Sub txtTargetTVD_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtTargetTVD, 50)
  End Select
End Sub

Private Sub txtTolerance_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
    Case 13     'Enter
      SendKeys "{TAB}"
    Case Else
      'Call TruncateField(txtTolerance, 50)
  End Select
    
End Sub


