VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmLASLogSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Curve Selection"
   ClientHeight    =   6150
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9495
   HelpContextID   =   75
   Icon            =   "frmLASLogSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkConvertToTVD 
      Alignment       =   1  'Right Justify
      Caption         =   "Convert Depth to TVD"
      Height          =   225
      Left            =   3750
      TabIndex        =   5
      Top             =   240
      Width           =   1965
   End
   Begin VB.TextBox txtRTEDepth 
      DataField       =   "Rig RT above Datum"
      Height          =   315
      HelpContextID   =   550
      Left            =   1890
      TabIndex        =   4
      Tag             =   "Rig RT above Datum"
      Top             =   180
      Width           =   1305
   End
   Begin TrueOleDBGrid80.TDBGrid dbgLASCurve 
      Height          =   4305
      Left            =   60
      TabIndex        =   2
      Top             =   780
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   7594
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Log Item"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Unit"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "API"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Description"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).ScrollBars=   2
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(9)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(11)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(14)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(15)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=9604"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=9525"
      Splits(0)._ColumnProps(20)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(3).Order=4"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   14215660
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=45,.parent=2,.namedParent=47"
      _StyleDefs(17)  =   "FilterBarStyle:id=48,.parent=1,.namedParent=50"
      _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=46,.parent=45"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=49,.parent=48"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=40,.parent=11"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=37,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=38,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=39,.parent=15"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=44,.parent=11"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=41,.parent=12"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=42,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=43,.parent=15"
      _StyleDefs(46)  =   "Named:id=29:Normal"
      _StyleDefs(47)  =   ":id=29,.parent=0"
      _StyleDefs(48)  =   "Named:id=30:Heading"
      _StyleDefs(49)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(50)  =   ":id=30,.wraptext=-1"
      _StyleDefs(51)  =   "Named:id=31:Footing"
      _StyleDefs(52)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(53)  =   "Named:id=32:Selected"
      _StyleDefs(54)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(55)  =   "Named:id=33:Caption"
      _StyleDefs(56)  =   ":id=33,.parent=30,.alignment=2"
      _StyleDefs(57)  =   "Named:id=34:HighlightRow"
      _StyleDefs(58)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(59)  =   "Named:id=35:EvenRow"
      _StyleDefs(60)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
      _StyleDefs(61)  =   "Named:id=36:OddRow"
      _StyleDefs(62)  =   ":id=36,.parent=29"
      _StyleDefs(63)  =   "Named:id=47:RecordSelector"
      _StyleDefs(64)  =   ":id=47,.parent=30"
      _StyleDefs(65)  =   "Named:id=50:FilterBar"
      _StyleDefs(66)  =   ":id=50,.parent=29"
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   5700
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3450
      TabIndex        =   0
      Top             =   5700
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   $"frmLASLogSelect.frx":000C
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   60
      TabIndex        =   6
      Top             =   5160
      Width           =   9405
   End
   Begin VB.Label lblRTEDepth 
      Caption         =   "RT Elevation"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   2265
   End
End
Attribute VB_Name = "frmLASLogSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 75

Option Explicit

Public AllOK As Boolean
Private m_PlotItems() As Integer
Private m_PlotItemNames() As String
Public LASFile As String
Public RTElevation As Double
Public DepthUnit As String
Public LASVersion As Single
Public LASStepDir As Single
Public LASWrap As Boolean
Public LASDelim As String
Public ConvertToTVD As Boolean
Public CurveCount As Long

Private xLAS As XArrayDB


Private Sub CancelButton_Click()
   AllOK = False
   Unload Me
End Sub


Private Sub dbgLASCurve_SelChange(Cancel As Integer)
   If dbgLASCurve.SelBookmarks.Count > 3 Then
      Cancel = True
      DoEvents
      MsgBox "Maximum of 3 curves can be selected.", vbOKOnly, "Curve Selection"
      Cancel = True
   End If
End Sub

Private Sub Form_Load()
Dim cu As PDSIUOM.UOM
Dim rs As ADODB.Recordset
Dim sSql As String
Dim X As Variant

   FontFormControls Me

   OKButton.Enabled = False
   OKButton.Caption = "Select"
   
   AllOK = False
   ConvertToTVD = False
   
   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date" ',Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
   'If szSurveyID <> "" Then
   '   sSQL = sSQL & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   'Else
      sSql = sSql & " AND Definitive_Survey <> 0"
      sSql = sSql & " AND Definitive_Survey IS NOT NULL"
   'End If
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.open sSql, cnRweb
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   If rs.State <> adStateOpen Then
      chkConvertToTVD.Enabled = False
   Else
      If rs.EOF And rs.BOF Then
         chkConvertToTVD.Enabled = False
      End If
   End If
   ReleaseObject rs
      
   Set rs = New ADODB.Recordset
   RWEB_Open
   sSql = "SELECT * FROM Well_Table " _
       & " WHERE Seq = " & SqlChar(Current.Well.ID)
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   'rs_WDS.Properties("Update Criteria") = adCriteriaKey
   If rs.RecordCount = 0 Then
       MsgBox "Unexpected error.  No data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
       Exit Sub
   End If
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   Set cu = New PDSIUOM.UOM
   cu.connectionString = cnRweb.connectionString
   cu.Load cu.connectionString, Cur_DisplayUnit
   
   X = cu.getX("Well_Table", "Rig_RT_above_Datum", rs.fields("Rig_RT_above_Datum"))
   lblRTEDepth.Caption = lblRTEDepth.Caption & " (" & cu.Label & ")"
   If IsNull(X) Then
        txtRTEDepth.Text = ""
    Else
        txtRTEDepth.Text = IIf(IsNull(X), "", Format(X, "#.00"))
   End If
   ReleaseObject rs
   ReleaseObject cu
   
'   PlotItem = 2
   
   ProcessLASFile

exit_sub:
   ReleaseObject rs
   ReleaseObject cu
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub

End Sub


Private Sub OKButton_Click()
Dim lVar As Long

   If dbgLASCurve.SelBookmarks.Count > 0 Then
      ReDim m_PlotItems(dbgLASCurve.SelBookmarks.Count - 1)
      ReDim m_PlotItemNames(dbgLASCurve.SelBookmarks.Count - 1)
      
      For lVar = 0 To dbgLASCurve.SelBookmarks.Count - 1
         m_PlotItems(lVar) = dbgLASCurve.SelBookmarks(lVar)
         m_PlotItemNames(lVar) = xLAS.value(m_PlotItems(lVar), 0)  'dbgLASCurve.SelBookmarks(0)
      Next
   Else
      MsgBox "No curve selected", vbOKOnly, "Curve Selection"
      Exit Sub
   End If
'   PlotItem = dbgLASCurve.RowBookmark(dbgLASCurve.row) 'dbgLASCurve.row + 1
'   'PlotItem = dbgLASCurve.RowTop
'   PlotItemName = xLAS.Value(PlotItem, 0)
   
   RTElevation = txtRTEDepth.Text
   DepthUnit = xLAS.value(0, 1)     'Depth Unit
   
   ConvertToTVD = (chkConvertToTVD.value = vbChecked)
   CurveCount = xLAS.Count(1)
   
   AllOK = True
   Unload Me
End Sub


Private Sub ProcessLASFile()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

Dim bInAsciiLog As Boolean
Dim bInVersion As Boolean
Dim bInCommand As Boolean
Dim bInComment As Boolean
Dim bInParameter As Boolean
Dim bInCurve As Boolean
Dim bInWell As Boolean

Dim sTxt As String
Dim sDepth As Single
Dim sGammaRay As Single

Dim iOfs As Integer
Dim iStart As Integer


Dim iPlotValue As Integer
Dim iLoop As Long
Dim bNoPlotData As Boolean
'Dim frmLASSelect As frmLASLogSelect
Dim CurveMNEM() As String
Dim CurveUNIT() As String
Dim CurveAPI() As String
Dim CurveDesc() As String
Dim nElements As Long
Dim sParamKey As String
Dim sParamValue

   ReDim CurveMNEM(0)
   ReDim CurveUNIT(0)
   ReDim CurveAPI(0)
   ReDim CurveDesc(0)
   
   LASVersion = 0
   LASDelim = ""
   LASStepDir = 0
   
   nElements = 0
   
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(LASFile, ForReading)
   
   'If Not oTS.AtEndOfStream Then
   '   sTxt = oTS.ReadLine
   'End If
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      
      bInComment = (Left$(sTxt, 1) = "#")
      bInCommand = (Left$(sTxt, 1) = "~")
      
      If bInCommand Then

         If Left$(sTxt, 2) = "~A" Then    'Ascii Log Data Section
            bInAsciiLog = True
            bInVersion = False
            bInWell = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~V" Then    'Version
            bInVersion = True
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~W" Then    'Well Information
            bInWell = True
            bInVersion = False
            bInAsciiLog = False
            bInParameter = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~P" Then    'Parameters
            bInParameter = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInCurve = False
         End If
         
         If Left$(sTxt, 2) = "~C" Then    'Curve Information
            bInCurve = True
            bInVersion = False
            bInWell = False
            bInAsciiLog = False
            bInParameter = False
         End If
      End If
   
      If Not bInCommand Then
         If bInComment Then
'            Debug.Print sTxt
         End If
         
         If bInVersion Then
            If Not bInComment Then
'               Debug.Print sTxt
               iStart = 1
               iOfs = InStr(iStart, sTxt, ".")
               If iOfs > 0 Then
                  sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  sTxt = Mid$(sTxt, iOfs + 1)
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ":")
                  If iOfs > 0 Then
                     sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  Else
                     sParamValue = Trim$(sTxt)
                  End If
                  
                  If UCase(sParamKey) = "VERS" Then
                     On Error Resume Next
                     LASVersion = val(sParamValue)
                     On Error GoTo 0
                  End If
                  
                  If UCase(sParamKey) = "WRAP" Then
                     On Error Resume Next
                     LASWrap = (UCase(sParamValue) = "YES")
                     On Error GoTo 0
                  End If
                  
                  If UCase(sParamKey) = "DLM" Then
                     On Error Resume Next
                     LASDelim = sParamValue
                     On Error GoTo 0
                  End If
               End If
            End If
         End If
         
         If bInWell Then
            If Not bInComment Then
'               Debug.Print sTxt
               iStart = 1
               iOfs = InStr(iStart, sTxt, ".")
               If iOfs > 0 Then
                  sParamKey = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  sTxt = Mid$(sTxt, iOfs + 3)
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ":")
                  If iOfs > 0 Then
                     sParamValue = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                  Else
                     sParamValue = Trim$(sTxt)
                  End If
                  
                  If UCase(sParamKey) = "STEP" Then
                     On Error Resume Next
                     LASStepDir = val(sParamValue)
                     On Error GoTo 0
                  End If
               End If
            End If
         End If
         
         If bInParameter Then
            If Not bInComment Then
'               Debug.Print sTxt
            End If
         End If
         
         If bInCurve Then
            If Not bInComment Then
'               Debug.Print sTxt
               
               
                  iStart = 1
                  iOfs = InStr(iStart, sTxt, ".")
                  If iOfs > 0 Then
                     nElements = nElements + 1
                     ReDim Preserve CurveMNEM(nElements)
                     ReDim Preserve CurveUNIT(nElements)
                     ReDim Preserve CurveAPI(nElements)
                     ReDim Preserve CurveDesc(nElements)
                     
                     CurveMNEM(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                     sTxt = Mid$(sTxt, iOfs + 1)
                     
                     If Left$(sTxt, 1) <> "" Then
                        iStart = 1
                        iOfs = InStr(iStart, sTxt, " ")
                        If iOfs > 0 Then
                           CurveUNIT(nElements) = Trim$(Mid$(sTxt, iStart, iOfs - 1))
                           sTxt = Mid$(sTxt, iOfs + 1)
                        End If
                     End If
                     
                     iStart = 1
                     iOfs = InStr(iStart, sTxt, ":")
                     If iOfs > 0 Then
                        CurveDesc(nElements) = Trim$(Mid$(sTxt, iOfs + 1))
                     End If
                  End If
               
            End If
         End If
         
         If bInAsciiLog Then
            Exit Do
         End If
      Else
'         Debug.Print sTxt
      End If
   
   Loop

   If LASVersion = 2 Or LASVersion = 3 Then
      If nElements > 0 Then
      
         Set xLAS = New XArrayDB
         xLAS.ReDim 0, nElements - 1, 0, 3
         
         For iLoop = 1 To nElements
            xLAS.value(iLoop - 1, 0) = CurveMNEM(iLoop)
            xLAS.value(iLoop - 1, 1) = CurveUNIT(iLoop)
            xLAS.value(iLoop - 1, 2) = CurveAPI(iLoop)
            xLAS.value(iLoop - 1, 3) = CurveDesc(iLoop)
         Next
         
         dbgLASCurve.Array = xLAS
         dbgLASCurve.ReBind
         
         OKButton.Enabled = True
      End If
   Else
      MsgBox "Unrecognized LAS file format.", vbCritical
   End If
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtRTEDepth_Validate(Cancel As Boolean)
   If Not IsNumeric(txtRTEDepth.Text) Then
      MsgBox "Expected a number", vbOKOnly, "Input Error"
      Cancel = True
   End If
End Sub

Public Property Get PlotItems() As Variant
   PlotItems = m_PlotItems
End Property

Public Property Get PlotItemNames() As Variant
   PlotItemNames = m_PlotItemNames
End Property

'Public Property Let PlotItem(ByVal vNewValue As Variant)'
'
'End Property
