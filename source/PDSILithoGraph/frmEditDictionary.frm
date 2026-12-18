VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form frmEditDictionary 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9120
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   9120
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picTile 
      Height          =   1545
      Left            =   9180
      ScaleHeight     =   1485
      ScaleWidth      =   3300
      TabIndex        =   17
      Top             =   315
      Width           =   3360
   End
   Begin VB.CommandButton cmdSaveAs 
      Caption         =   "Save As..."
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3795
      TabIndex        =   10
      ToolTipText     =   "Remove lithology image from list"
      Top             =   3690
      Width           =   1350
   End
   Begin VB.Frame Frame1 
      Height          =   3585
      Left            =   5655
      TabIndex        =   14
      Top             =   -30
      Width           =   3405
      Begin VB.CheckBox chkStretchPreview 
         Caption         =   "Stretch Preview"
         Height          =   390
         Left            =   1785
         TabIndex        =   4
         Top             =   2190
         Width           =   1440
      End
      Begin VB.CommandButton cmdPasteFromClipboard 
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   960
         MaskColor       =   &H00FFFFFF&
         Picture         =   "frmEditDictionary.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Paste from clipboard"
         Top             =   3000
         Width           =   780
      End
      Begin VB.CommandButton cmdCopyToClipboard 
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   120
         MaskColor       =   &H00FFFFFF&
         Picture         =   "frmEditDictionary.frx":0524
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Copy image to clipboard"
         Top             =   3015
         Width           =   780
      End
      Begin VB.PictureBox picPreview 
         AutoRedraw      =   -1  'True
         AutoSize        =   -1  'True
         Height          =   990
         Left            =   120
         ScaleHeight     =   62
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   104
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1935
         Width           =   1620
      End
      Begin VB.TextBox txtCode 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   105
         Locked          =   -1  'True
         MaxLength       =   4
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   480
         Width           =   960
      End
      Begin VB.TextBox txtDescription 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   105
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "Text1"
         Top             =   1215
         Width           =   3120
      End
      Begin VB.CommandButton cmdChoose 
         Caption         =   "Change Image..."
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   1800
         TabIndex        =   7
         ToolTipText     =   "Select image for lithology data"
         Top             =   3000
         Width           =   1410
      End
      Begin VB.Label Label1 
         Caption         =   "Code"
         Height          =   330
         Left            =   105
         TabIndex        =   16
         Top             =   225
         Width           =   1035
      End
      Begin VB.Label Label2 
         Caption         =   "Description"
         Height          =   330
         Left            =   105
         TabIndex        =   15
         Top             =   960
         Width           =   1035
      End
   End
   Begin MSComDlg.CommonDialog cdlg 
      Left            =   1020
      Top             =   4425
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6270
      TabIndex        =   11
      ToolTipText     =   "Discard all changes and close window"
      Top             =   3690
      Width           =   1350
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7680
      TabIndex        =   12
      ToolTipText     =   "Save current dictionary and close window"
      Top             =   3690
      Width           =   1350
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "Remove"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1440
      TabIndex        =   9
      ToolTipText     =   "Remove lithology image from list"
      Top             =   3690
      Width           =   1350
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   30
      TabIndex        =   8
      ToolTipText     =   "Add image for existing lithology"
      Top             =   3690
      Width           =   1350
   End
   Begin VB.PictureBox picImage 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   420
      Left            =   135
      ScaleHeight     =   360
      ScaleWidth      =   720
      TabIndex        =   13
      Top             =   4425
      Width           =   780
   End
   Begin TrueOleDBGrid80.TDBGrid dtG 
      Height          =   3480
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   5550
      _ExtentX        =   9790
      _ExtentY        =   6138
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Code"
      Columns(0).DataField=   "Code"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Image"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Description"
      Columns(2).DataField=   "Description"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).AnchorRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   7
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1640"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerStyle=0"
      Splits(0)._ColumnProps(3)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(4)=   "Column(0)._WidthInPix=1561"
      Splits(0)._ColumnProps(5)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(6)=   "Column(0).AllowSizing=0"
      Splits(0)._ColumnProps(7)=   "Column(0)._ColStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1958"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerStyle=0"
      Splits(0)._ColumnProps(12)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._WidthInPix=1879"
      Splits(0)._ColumnProps(14)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowSizing=0"
      Splits(0)._ColumnProps(16)=   "Column(1)._ColStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(18)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(19)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=4577"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerStyle=0"
      Splits(0)._ColumnProps(22)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._WidthInPix=4498"
      Splits(0)._ColumnProps(24)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(26)=   "Column(2)._ColStyle=0"
      Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Segoe UI"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Segoe UI"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowDelete     =   -1  'True
      AllowUpdate     =   0   'False
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      RowDividerStyle =   6
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   13160660
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
      DirectionAfterEnter=   1
      DirectionAfterTab=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Segoe UI"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36,.bgcolor=&H80000001&"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4,.namedParent=37"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6,.namedParent=38"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2,.locked=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2,.locked=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Named:id=33:Normal"
      _StyleDefs(45)  =   ":id=33,.parent=0"
      _StyleDefs(46)  =   "Named:id=34:Heading"
      _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(48)  =   ":id=34,.wraptext=-1,.bold=0,.fontsize=900,.italic=0,.underline=0"
      _StyleDefs(49)  =   ":id=34,.strikethrough=0,.charset=0"
      _StyleDefs(50)  =   ":id=34,.fontname=Segoe UI"
      _StyleDefs(51)  =   "Named:id=35:Footing"
      _StyleDefs(52)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(53)  =   "Named:id=36:Selected"
      _StyleDefs(54)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(55)  =   "Named:id=37:Caption"
      _StyleDefs(56)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(57)  =   "Named:id=38:HighlightRow"
      _StyleDefs(58)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(59)  =   "Named:id=39:EvenRow"
      _StyleDefs(60)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(61)  =   "Named:id=40:OddRow"
      _StyleDefs(62)  =   ":id=40,.parent=33"
      _StyleDefs(63)  =   "Named:id=41:RecordSelector"
      _StyleDefs(64)  =   ":id=41,.parent=34"
      _StyleDefs(65)  =   "Named:id=42:FilterBar"
      _StyleDefs(66)  =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "frmEditDictionary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim isLithologyDictionary As Boolean

Dim dict As LithoDictionary
Dim dictelement As ElementDictionary

Dim adr As New ADODB.Recordset
Dim adrLain As New ADODB.Recordset
Dim adrOriginal As ADODB.Recordset
Dim result As Boolean
Dim isDirty As Boolean
Dim sDefaultFolder As String
Dim strLTDFile As String

'AS-20141009
Const MAX_IMAGE_HEIGHT As Long = 45 'pixel
Const MAX_IMAGE_WIDTH As Long = 45  'pixel

Public Property Let DefaultFolder(Value As String)
    sDefaultFolder = Value
End Property

Public Property Get DefaultFolder() As String
    DefaultFolder = sDefaultFolder
End Property


Public Function EditElementDictionary(ByRef lithoDict As ElementDictionary) As Boolean
    
    isLithologyDictionary = False

    Dim strFilename As String
    Dim strMsg As String
    Dim fld As ADODB.Field
    Dim strImageType As String
    Dim strOldLTD As String
    Dim strBakLTD As String
    Dim strBak2LTD As String
    Dim strExistFile As String
    On Error GoTo err_handler
    
    isDirty = (Trim(lithoDict.FileName) = "")
    strLTDFile = Trim(lithoDict.FileName)
showme:

    If lithoDict.Items Is Nothing Then
      strMsg = "Dictionary file is not set"
      strMsg = strMsg & ". Please use Admin menu to change it."
        Err.Raise vbObjectError, "PDSILithoGraph", strMsg
    End If
    
    If lithoDict.Items.State <> adStateOpen Then
      strMsg = "Dictionary file cannot be found"
      If Trim(sDefaultFolder) <> "" Then
         strMsg = strMsg & " in " & sDefaultFolder
      End If
      strMsg = strMsg & ". Please use Admin menu to change it."
      
        Err.Raise vbObjectError, "PDSILithoGraph", strMsg
    End If

'lithoDict.Items isinya full tetapi difilter
'saat dicopy ke adr, hanya dicopy yang E. sisanya memang tidak masuk ke adr
'    strImageType = ""
    If lithoDict.Items.Fields.Count > 4 Then
'       strImageType = "E"
       Set adr = copyRecordsetEx(lithoDict.Items, "E")
      'utk selamatkan sisanya (L), harus dicopykan ke sebuah variable.
      'nanti saat sebelum add, dijadikan satu dulu
      'dim adrL = copyRecordset(lithoDict.ITems, "L")
      'sisanya bisa L, bisa E. tergantung isi strImageType
      Dim strOriginFilter As String
      strOriginFilter = ""
      If lithoDict.Items.Filter <> adFilterNone Then
          strOriginFilter = lithoDict.Items.Filter
      End If
      lithoDict.Items.Filter = adFilterNone
      Set adrLain = copyRecordsetEx(lithoDict.Items, "L")
      If strOriginFilter <> "" Then
          lithoDict.Items.Filter = strOriginFilter
      End If
      If adrOriginal Is Nothing Then
          Set adrOriginal = copyRecordsetEx(lithoDict.Items, "E")
      End If
'      If (IsOldVersion = False) Then
'         adr.Filter = "ImageType = '" & strImageType & "'"
'         adrOriginal.Filter = "ImageType = '" & strImageType & "'"
'      End If
'    Else
'      Set adr = copyRecordset(lithoDict.Items)
'      If adrOriginal Is Nothing Then
'          Set adrOriginal = copyRecordset(lithoDict.Items)
'      End If
       adr.Filter = "ImageType = 'E'"
       adrOriginal.Filter = "ImageType = 'E'"
    Else
      strOldLTD = Trim(lithoDict.FileName)
      strBakLTD = Left(strOldLTD, Len(strOldLTD) - 3) + "bak"
      strBak2LTD = Left(strOldLTD, Len(strOldLTD) - 3) + "bak2"
      strExistFile = Dir$(strBakLTD)
      If strExistFile <> "" Then
          Kill strBakLTD
          FileCopy strOldLTD, strBakLTD
      Else
          FileCopy strOldLTD, strBak2LTD
      End If

      Set adr = copyRecordsetEx(lithoDict.Items, "E")
      Set adrLain = copyRecordsetEx(lithoDict.Items, "L")
      If strOriginFilter <> "" Then
          lithoDict.Items.Filter = strOriginFilter
      End If
      If adrOriginal Is Nothing Then
          Set adrOriginal = copyRecordsetEx(lithoDict.Items, "E")
      End If
       adr.Filter = "ImageType = 'E'"
       adrOriginal.Filter = "ImageType = 'E'"
    End If
    
'    If lithoDict.Items.Fields.Count > 4 Then
'       adr.Filter = "ImageType = 'E'"
'       adrOriginal.Filter = "ImageType = 'E'"
'    End If
    
    Set dictelement = lithoDict
    If Not (adr Is Nothing) Then
        If adr.State = adStateOpen Then
            Set dtG.DataSource = adr
            If adr.RecordCount > 0 Then
              adr.MoveFirst
            End If
        End If
    End If
    If Trim(lithoDict.FileName) <> "" Then
        Me.Caption = "Edit " & lithoDict.FileName
        strFilename = lithoDict.FileName
    Else
        Me.Caption = "Edit [new dictionary]"
        strFilename = ""
    End If
    
    If Not (dictelement Is Nothing) Then
      If dictelement.Items.Fields.Count = 4 Then
           MsgBox "File default.ltd is old version. Upgrade process has been done." & vbCrLf & "Please, re-Open Element Dictionary window to load new version. ", vbExclamation
           EditElementDictionary = True
           Exit Function
      End If
    End If


    Me.Show vbModal
    
    If result And isDirty Then
      If lithoDict.Items.Fields.Count > 4 Then
      'add semua isi adrLain ke adr
        If adrLain.RecordCount > 0 Then
            adrLain.MoveFirst
            Do While Not adrLain.EOF
                adr.AddNew
                For Each fld In adrLain.Fields
                    If fld.Name = "Image" Then
                        adr(fld.Name).AppendChunk adrLain(fld.Name).GetChunk(16384)
                    Else
                        adr(fld.Name) = adrLain(fld.Name)
                    End If
                Next
                adr.Update
                adrLain.MoveNext
            Loop
        End If
        Set dictelement.Items = adr    ''adr (hanya yg E) diset ke dictElement
        
        If Trim(strFilename) = "" Then
        
            If MsgBox("New dictionary data not saved yet. Save?", vbQuestion + vbYesNo) = vbYes Then
            
                With cdlg
                    .DialogTitle = "Save New Dictionary"
                    .DefaultExt = "ltd"
                    .Filter = "R-Web Element Dictionary (*.ltd)|*.ltd"
                    .CancelError = False
                    .InitDir = sDefaultFolder
                    .ShowSave
                End With
            
                strFilename = cdlg.FileName
                
            End If
        
        End If
        
        If Trim(strFilename) <> "" Then
            If dictelement.Save(strFilename, True) Then     'dictElement disave. jadi yg non E sudah tidak terbawa dari awal
                EditElementDictionary = result
                Unload Me
            Else
                GoTo showme
            End If
        Else
            GoTo showme
        End If
        End If
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".EditElementDictionary"
    Resume exit_function
    
End Function



Public Function EditDictionary(ByRef lithoDict As LithoDictionary) As Boolean
    
    isLithologyDictionary = True
    
    Dim strFilename As String
    Dim strMsg As String
    Dim fld As ADODB.Field
    
    On Error GoTo err_handler
    
    isDirty = (Trim(lithoDict.FileName) = "")
    strLTDFile = Trim(lithoDict.FileName)
    
showme:

    If lithoDict.Items Is Nothing Then
      strMsg = "Dictionary file is not set"
      strMsg = strMsg & ". Please use Admin menu to change it."
        Err.Raise vbObjectError, "PDSILithoGraph", strMsg
    End If
    
    If lithoDict.Items.State <> adStateOpen Then
      strMsg = "Dictionary file cannot be found"
      If Trim(sDefaultFolder) <> "" Then
         strMsg = strMsg & " in " & sDefaultFolder
      End If
      strMsg = strMsg & ". Please use Admin menu to change it."
      
        Err.Raise vbObjectError, "PDSILithoGraph", strMsg
    End If

'lithoDict.Items isinya full tetapi difilter
'saat dicopy ke adr, hanya dicopy yang L. sisanya memang tidak masuk ke adr

    If lithoDict.Items.Fields.Count > 4 Then
       Set adr = copyRecordsetEx(lithoDict.Items, "L")
      'utk selamatkan sisanya (E), harus dicopykan ke sebuah variable.
      'nanti saat sebelum add, dijadikan satu dulu
      'dim adrL = copyRecordset(lithoDict.ITems, "L")
      'sisanya bisa L, bisa E. tergantung isi strImageType
      Dim strOriginFilter As String
      strOriginFilter = ""
      If lithoDict.Items.Filter <> adFilterNone Then
          strOriginFilter = lithoDict.Items.Filter
      End If
      lithoDict.Items.Filter = adFilterNone
      Set adrLain = copyRecordsetEx(lithoDict.Items, "E")
      If strOriginFilter <> "" Then
          lithoDict.Items.Filter = strOriginFilter
      End If
      If adrOriginal Is Nothing Then
          Set adrOriginal = copyRecordsetEx(lithoDict.Items, "L")
      End If
   Else
      Set adr = copyRecordsetEx(lithoDict.Items, "L")
      If adrOriginal Is Nothing Then
          Set adrOriginal = copyRecordsetEx(lithoDict.Items, "L")
      End If
   End If
    
    If lithoDict.Items.Fields.Count > 4 Then
       adr.Filter = "ImageType = 'L'"
       adrOriginal.Filter = "ImageType = 'L'"
    End If
    Set dict = lithoDict
    Set dtG.DataSource = adr
    
    If adr.RecordCount > 0 Then
       adr.MoveFirst
    End If
    If Trim(lithoDict.FileName) <> "" Then
        Me.Caption = "Edit " & lithoDict.FileName
        strFilename = lithoDict.FileName
    Else
        Me.Caption = "Edit [new dictionary]"
        strFilename = ""
    End If

    If Not (dict Is Nothing) Then
      If dict.Items.Fields.Count = 4 Then
           MsgBox "File default.ltd is old version. Upgrade process has been done." & vbCrLf & "Please, re-Open Lithology Dictionary window to load new version. ", vbExclamation
           EditDictionary = True
           Exit Function
      End If
    End If

    Me.Show vbModal
    
    If result And isDirty Then
    
      'If .ltd file is new version
      If lithoDict.Items.Fields.Count > 4 Then
        'add semua isi adrLain ke adr
        If adrLain.RecordCount > 0 Then
            adrLain.MoveFirst
            Do While Not adrLain.EOF
                adr.AddNew
                For Each fld In adrLain.Fields
                    If fld.Name = "Image" Then
                        adr(fld.Name).AppendChunk adrLain(fld.Name).GetChunk(16384)
                    Else
                        adr(fld.Name) = adrLain(fld.Name)
                    End If
                Next
                adr.Update
                adrLain.MoveNext
            Loop
        End If
      End If
        Set dict.Items = adr
        
        If Trim(strFilename) = "" Then
        
            If MsgBox("New dictionary data not saved yet. Save?", vbQuestion + vbYesNo) = vbYes Then
            
                With cdlg
                    .DialogTitle = "Save New Dictionary"
                    .DefaultExt = "ltd"
                    .Filter = "R-Web Lithology Dictionary (*.ltd)|*.ltd"
                    .CancelError = False
                    .InitDir = sDefaultFolder
                    .ShowSave
                End With
            
                strFilename = cdlg.FileName
                
            End If
        
        End If
        
        If Trim(strFilename) <> "" Then
            If dict.Save(strFilename, True) Then
                EditDictionary = result
                Unload Me
            Else
                GoTo showme
            End If
        Else
            GoTo showme
        End If
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".EditDictionary"
    Resume exit_function
    
End Function

Private Function copyRecordset(Source As ADODB.Recordset) As ADODB.Recordset
Dim rs As New ADODB.Recordset
Dim fld As ADODB.Field
Dim rec As ADODB.Record

    On Error GoTo err_handler
    
    For Each fld In Source.Fields
        rs.Fields.Append fld.Name, fld.Type, fld.DefinedSize
    Next
    rs.Open
    
    If Source.RecordCount > 0 Then
        Source.MoveFirst
        Do While Not Source.EOF
            rs.AddNew
            For Each fld In Source.Fields
                If fld.Name = "Image" Then
                    rs(fld.Name).AppendChunk Source(fld.Name).GetChunk(16384)
                Else
                    rs(fld.Name) = Source(fld.Name)
                End If
            Next
            rs.Update
        
            Source.MoveNext
        Loop
    End If
    
    Set copyRecordset = rs
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".copyRecordset"
    Resume exit_function
    
End Function

Private Function copyRecordsetEx(Source As ADODB.Recordset, ByVal strImageType As String) As ADODB.Recordset
Dim rs As New ADODB.Recordset
Dim fld As ADODB.Field
Dim rec As ADODB.Record
Dim strOriginFilter As String
Dim strNewLTD As String
Dim strOldLTD As String
Dim strExistFile As String

    On Error GoTo err_handler
    'Add by Erwin, March 22, 2016
    ' Check number of field then update flag
    If (Source.Fields.Count > 4) Then
       IsOldVersion = False
       'Add by Erwin, March 22, 2016
       'Remove filter, because one .ltd file for Litho and Element
       strOriginFilter = ""
       If Source.Filter <> adFilterNone Then
          strOriginFilter = Source.Filter
       End If
       Source.Filter = "ImageType = '" & strImageType & "'"
    Else
       IsOldVersion = True
    End If
    
    For Each fld In Source.Fields
        rs.Fields.Append fld.Name, fld.Type, fld.DefinedSize
    Next
    If (IsOldVersion = True) Then
        rs.Fields.Append "ImageType", adChar, 2
        rs.Open
        If Source.RecordCount > 0 Then
            Source.MoveFirst
             Do While Not Source.EOF
                 rs.AddNew
                 For Each fld In Source.Fields
                     If fld.Name = "Image" Then
                         rs(fld.Name).AppendChunk Source(fld.Name).GetChunk(16384)
                     Else
                         rs(fld.Name) = Source(fld.Name)
                     End If
                 Next
                 rs("ImageType") = "L"
                 rs.Update
             
                 Source.MoveNext
             Loop
        End If
        strNewLTD = Left(strLTDFile, Len(strLTDFile) - 3) + "new"
        strOldLTD = Left(strLTDFile, Len(strLTDFile) - 3) + "bak"
        'Erwin
        'perlu hapus dulu .new
        Dim filesystemobject As Object
        strExistFile = Dir$(strNewLTD)
        If strExistFile <> "" Then
            Set filesystemobject = CreateObject("Scripting.filesystemobject")
            filesystemobject.DeleteFile strNewLTD, True
        End If
        rs.Save strNewLTD, adPersistADTG
        strExistFile = Dir$(strOldLTD)
        If strExistFile <> "" Then
             Kill strOldLTD
        End If
        FileCopy strLTDFile, strOldLTD
        strExistFile = Dir$(strLTDFile)
        If strExistFile <> "" Then
             Kill strLTDFile
        End If
        FileCopy strNewLTD, strLTDFile
    Else
        rs.Open
    End If
    
    If Not (IsOldVersion And strImageType = "E") Then
         If Source.RecordCount > 0 Then
             Source.MoveFirst
             Do While Not Source.EOF
                 rs.AddNew
                 For Each fld In Source.Fields
                     If fld.Name = "Image" Then
                         rs(fld.Name).AppendChunk Source(fld.Name).GetChunk(16384)
                     Else
                         'Check if there is field ImageType -> New Version
                         If fld.Name = "ImageType" Then
                            rs(fld.Name) = strImageType
                         Else
                            rs(fld.Name) = Source(fld.Name)
                         End If
                     End If
                 Next
                 rs.Update
             
                 Source.MoveNext
             Loop
         End If
    End If
    'Add by Erwin, March 22, 2016
    ' Check number of field then update flag
    If strOriginFilter <> "" Then
       Source.Filter = strOriginFilter
    Else
       Source.Filter = adFilterNone
    End If
    Set copyRecordsetEx = rs
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".copyRecordset"
    Resume exit_function
    
End Function
Private Sub chkStretchPreview_Click()
    showData adr
End Sub

Private Sub cmdAdd_Click_Element()
    If dictelement Is Nothing Then Exit Sub
    If dictelement.Items.Fields.Count = 4 Then
         MsgBox "File default.ltd is old version. Upgrade process has been done." & vbCrLf & "Please, re-Open Element Dictionary window to load new version. ", vbExclamation
         Exit Sub
    End If
    On Error GoTo err_handler

    Dim rs As ADODB.Recordset
    Set rs = dictelement.GetElementList()
    
    If Not rs Is Nothing Then
        Dim frm As New frmLU_Litho
        Dim lid As LithoImageData
        frm.Caption = "Select Element"
        Set lid = frm.ShowElementLookup(rs)
        If Not lid Is Nothing Then
            
            Dim adrClone As ADODB.Recordset
            Set adrClone = adr.Clone
            adrClone.Filter = "Code=" & lid.code
            If Not adrClone.EOF Then
                MsgBox "Element data [code=" & lid.code & "] is already exist", vbExclamation
                Exit Sub
            End If
            
            adr.AddNew
            adr("Code") = lid.code
            adr("Description") = lid.Description
            If (IsOldVersion = False) Then
               adr("ImageType") = "E"
            End If
            
            showData adr
            
            isDirty = True
        End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdAdd_Click"
    Resume exit_sub
    

End Sub

Private Sub cmdAdd_Click()

   If Not isLithologyDictionary Then
      cmdAdd_Click_Element
      Exit Sub
   End If
   
    If dict Is Nothing Then Exit Sub

    On Error GoTo err_handler

    Dim rs As ADODB.Recordset
    Set rs = dict.GetLithologyList()
    
    If Not rs Is Nothing Then
        Dim frm As New frmLU_Litho
        Dim lid As LithoImageData
        frm.Caption = "Select Lithology"
        Set lid = frm.ShowLookup(rs)
        If Not lid Is Nothing Then
            
            Dim adrClone As ADODB.Recordset
            Set adrClone = adr.Clone
            adrClone.Filter = "Code=" & lid.code
            If Not adrClone.EOF Then
                MsgBox "Lithology data [code=" & lid.code & "] is already exist", vbExclamation
                Exit Sub
            End If
            
            adr.AddNew
            adr("Code") = lid.code
            adr("Description") = lid.Description
            If (IsOldVersion = False) Then
               adr("ImageType") = "L"
            End If
            
            showData adr
            
            isDirty = True
        End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdAdd_Click"
    Resume exit_sub
    
End Sub


Private Sub cmdCopyToClipboard_Click()

    On Error GoTo err_handler

    Dim imgData() As Byte
    Dim gr As LithoGraph
    Set gr = New LithoGraph
    
    If Trim(adr("Image")) = "" Then
      MsgBox "No image can be copied to clipboard.", vbInformation, "Warning"
      Exit Sub
    End If
    
    imgData = adr("Image")
    If gr.LoadImageFromStream(imgData) Then
        Dim pic As PictureBox
        Set pic = Me.Controls.Add("VB.PictureBox", "picTemp")
        
        pic.AutoSize = True
        pic.AutoRedraw = True
        pic.BorderStyle = 0
        pic.ClipControls = False
        pic.Cls
        
        pic.height = gr.GetHeight * Screen.TwipsPerPixelY
        pic.width = gr.GetWidth * Screen.TwipsPerPixelX
        
        gr.Draw pic, False
        
        Clipboard.Clear
        Clipboard.SetData pic.Image
        
        Me.Controls.Remove "picTemp"
        Set pic = Nothing
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdCopyToClipboard_Click"
    Resume exit_sub
    
End Sub

Private Sub cmdPasteFromClipboard_Click()

    On Error GoTo err_handler
    
    Dim imgData() As Byte
    Dim gr As LithoGraph
    
    If Clipboard.GetFormat(vbCFBitmap) Then
        Set gr = New LithoGraph
        gr.LoadImageFromClipboard
        
        'validate image size
        'rule:
        '1. image must be 45x45 pixels
        '2. maximum image file size between 5-10kb
        If (gr.GetWidth > 45 And gr.GetHeight > 45) Then
            Dim strMessage As String
            strMessage = "Image size in clipboard is bigger than 45x45 pixels. Crop to 45x45 pixels and save image?"
            If MsgBox(strMessage, vbQuestion + vbYesNo, "Image Validation") = vbYes Then
               Dim blnResult As Boolean
               blnResult = gr.Crop(MAX_IMAGE_WIDTH, MAX_IMAGE_HEIGHT)
               If Not blnResult Then
                  MsgBox "Failed to crop image. Clipboard data cannot be saved.", vbInformation
                  GoTo exit_sub
               End If
            Else
               GoTo exit_sub
            End If
         ElseIf (gr.GetWidth <> 45 And gr.GetHeight <> 45) Then
            MsgBox "Image size must be 45x45 pixels.", vbInformation, "Image Validation"
            GoTo exit_sub
        End If
        
        picPreview.Cls
        gr.Draw picPreview, False
        If gr.SaveToStream_PNG(imgData) Then
            adr("Image") = imgData
            adr.Update
            isDirty = True
        End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdPasteFromClipboard_Click"
    Resume exit_sub
        
End Sub

Private Sub cmdRemove_Click()

    On Error GoTo err_handler
    If Not (dictelement Is Nothing) Then
      If dictelement.Items.Fields.Count = 4 Then
           MsgBox "File default.ltd is old version. Upgrade process has been done." & vbCrLf & "Please, re-Open Element Dictionary window to load new version. ", vbExclamation
           Exit Sub
      End If
    End If
    If Not (dict Is Nothing) Then
      If dict.Items.Fields.Count = 4 Then
           MsgBox "File default.ltd is old version. Upgrade process has been done." & vbCrLf & "Please, re-Open Element Dictionary window to load new version. ", vbExclamation
           Exit Sub
      End If
    End If

    If isReady(True) Then
        If MsgBox("Delete lithology image for " & _
                adr("Description") & " [code = " & adr("Code") & "]?", vbQuestion + vbYesNo, "Delete") = vbYes Then

            Dim currentBookmark As Variant
            currentBookmark = adr.Bookmark

            adr.Delete
            
            adr.Bookmark = currentBookmark

            showData adr
            
            isDirty = True
        End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdRemove_Click"
    Resume exit_sub
        
End Sub

Private Sub cmdSaveAs_Click()

    On Error GoTo err_handler

    With cdlg
        .DialogTitle = "Save Dictionary As"
        .DefaultExt = "ltd"
        .Filter = "R-Web Lithology Dictionary (*.ltd)|*.ltd"
        .CancelError = False
        .InitDir = sDefaultFolder
        .ShowSave
    End With
    
    Dim strFilename As String
    strFilename = cdlg.FileName
    
    If Trim(strFilename) <> "" Then
        Set dict.Items = adr
        If dict.Save(strFilename) Then
            Me.Caption = "Edit " & dict.FileName
            isDirty = False
        End If
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdSaveAs_Click"
    Resume exit_sub
    
End Sub

Private Sub cmdCancel_Click()
    If isLithologyDictionary Then
       Set dict.Items = adrOriginal
    Else
       Set dictelement.Items = adrOriginal
    End If
    result = False
    Unload Me
End Sub

Private Sub cmdClose_Click()
    result = True
    Unload Me
End Sub

Private Sub cmdChoose_Click()
    
    On Error GoTo err_handler
    Dim strTitle As String
    
    If isLithologyDictionary Then
        strTitle = "Choose Lithology Image"
    Else
        strTitle = "Choose Element Image"
    End If
    With cdlg
        .DialogTitle = strTitle '"Choose Lithology Image"
        .DefaultExt = "PNG"
        '.Filter = "Image files (*.jpg,*.jpeg,*.png,*.bmp)|*.JPG;*.JPEG;*.PNG;*.BMP"
        .Filter = "Bitmap files (*.bmp)|*.BMP|JPEG (*.jpg)|*.jpg;*.jpeg|PNG (*.png)|;*.png|All supported picture files (*.bmp;*.jpg;*.jpeg;*.png)|*.bmp;*.jpg;*.jpeg;*.png"
        '.Filter = "Image files (*.png)|*.PNG"
        .CancelError = False
        .InitDir = sDefaultFolder
        .ShowOpen
    End With
    
    Dim strFilename As String
    strFilename = cdlg.FileName
    If Trim(strFilename) <> "" Then

        FileToBlob strFilename, adr("Image"), 16384

        adr.Update
        
        showData adr
        
        isDirty = True
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdChoose_Click"
    Resume exit_sub
    
End Sub


Private Sub showData(adr As ADODB.Recordset)

    On Error GoTo err_handler
    
    Dim imgData() As Byte
    Dim lg As New LithoGraph
    
    If adr.RecordCount > 0 Then
    
        If adr.BOF Then adr.MoveFirst
        If adr.EOF Then adr.MoveLast
        
        txtCode.Text = adr("Code")
        txtDescription.Text = adr("Description")
    
        If Not IsNull(adr("Image")) Then
            If Not IsEmpty(adr("Image")) Then
                imgData = adr("Image")
                lg.LoadImageFromStream imgData
                picPreview.Cls
                lg.Draw picPreview, (chkStretchPreview.Value = vbChecked)
                
            Else
                picPreview.Cls
            End If
        Else
            picPreview.Cls
        End If
    Else
        txtCode.Text = ""
        txtDescription.Text = ""
        picPreview.Cls
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".showData"
    Resume exit_sub
        
End Sub

Private Function isReady(Optional isShowMessage As Boolean = False) As Boolean
    If adr Is Nothing Then
        If isShowMessage Then
            MsgBox "Dictionary file is not available", vbExclamation
        End If
        Exit Function
    Else
        If adr.State <> adStateOpen Then
            If isShowMessage Then
                MsgBox "Dictionary file is closed", vbExclamation
            End If
            Exit Function
        End If
    End If
    isReady = True
End Function

Private Sub dtG_Error(ByVal DataError As Integer, Response As Integer)
    If Trim(txtCode.Text) = "" Then
        MsgBox "Code must not empty", vbExclamation
    Else
        If Not IsNumeric(Trim(txtCode.Text)) Then
            MsgBox "Code must have a numeric value", vbExclamation
        End If
    End If
    
    Response = 0
End Sub

Private Sub dtG_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    
    On Error GoTo err_handler
    
    Dim rpos As Long
    Dim imgData() As Byte
    Dim adrClone As ADODB.Recordset
    Dim lg As New LithoGraph

    rpos = Val(Bookmark)
    Set adrClone = adr.Clone
    
    adrClone.Bookmark = Bookmark

    If Col = 1 Then
        If Not IsNull(adrClone.Fields("Image").Value) Then
            If Not IsEmpty(adrClone.Fields("Image").Value) Then
                imgData = adrClone.Fields("Image").Value
                If lg.LoadImageFromStream(imgData) Then
                    picImage.Cls
                    
                    lg.Fill picImage, 0, 0, picImage.width, picImage.height
                    
                    CellStyle.ForegroundPicture = picImage.Image
                    CellStyle.ForegroundPicturePosition = dbgFPPictureOnly
                    CellStyle.TransparentForegroundPicture = False
                End If
            End If
        End If
    End If

exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".dtG_FetchCellStyle"
    Resume exit_sub
    
End Sub

Private Sub dtG_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Not (adr Is Nothing) Then
        If (adr.State = adStateOpen) Then
            showData adr
        End If
    End If
End Sub

Private Sub Form_Load()
    picImage.Visible = False
    Screen.MousePointer = vbDefault
End Sub


