VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmReportViewer 
   ClientHeight    =   6450
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8940
   LinkTopic       =   "Form1"
   ScaleHeight     =   6450
   ScaleWidth      =   8940
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picLogo 
      Height          =   465
      Left            =   5160
      ScaleHeight     =   405
      ScaleWidth      =   1035
      TabIndex        =   1
      Top             =   5910
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   4050
      Top             =   5850
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer 
      Height          =   5745
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   8565
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   -1  'True
   End
End
Attribute VB_Name = "frmReportViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type ImageStruct
    Left As Double
    Top As Double
    Width As Double
    Height As Double
    HorizontalAspectRatio As Double
    VerticalAspectRatio As Double
End Type

Private mstrTemplatePath As String
Private mobjData As ADODB.Recordset
Private WithEvents objPageHeader As CRAXDRT.Section
Attribute objPageHeader.VB_VarHelpID = -1
Private WithEvents objReportHeader As CRAXDRT.Section
Attribute objReportHeader.VB_VarHelpID = -1
Private typPicReportHeaderInfo As ImageStruct
Private typPicPageHeaderInfo As ImageStruct
'

Public Sub Init(ByRef TemplatePath As String, Optional ByRef Data As ADODB.Recordset)
    
    mstrTemplatePath = TemplatePath
    Set mobjData = Data
    
End Sub

Private Sub Form_Activate()
    'CRViewer.Refresh
End Sub

Private Sub Form_Load()

    On Error Resume Next
    
    If Dir(mstrTemplatePath) = "" Then
        Exit Sub
    End If
    
    Me.CRViewer.EnableExportButton = True
    
    Dim objApp As New CRAXDRT.Application
    Dim objReport As CRAXDRT.Report
    Set objReport = objApp.OpenReport(mstrTemplatePath, 1)
    
    If Not mobjData Is Nothing Then
        '//Data.MoveFirst
        objReport.Database.SetDataSource mobjData, 3, 1
        '//objReport.VerifyOnEveryPrint = True
    End If
    
    'Get reference to page header and report header
    Set objPageHeader = objReport.Sections("PHa")
    Set objReportHeader = objReport.Sections("RH")
    
    SetLogoAttributes
    Dim i As Integer
    For i = 1 To objReport.FormulaFields.Count
        If objReport.FormulaFields(i).Name = "{@ReportTitle}" Then
            objReport.FormulaFields(i).Text = """R-WEB " & gstrRWebVersion & " Security Report"""
        End If
    Next i

    CRViewer.ReportSource = objReport
    CRViewer.ViewReport
    
    Timer1.Enabled = True

    Set objReport = Nothing
    Set objApp = Nothing
    
End Sub

Private Sub SetLogoAttributes()
    
    Dim adrLogo As ADODB.Recordset
    Set adrLogo = ReportHelper.GetLogoData("security.rpt") '//("WPSample.rpt")
    
    With typPicReportHeaderInfo
        .Left = adrLogo("LogoObject1Left")
        .Top = adrLogo("LogoObject1Top")
        .Width = adrLogo("LogoWidth")
        .Height = adrLogo("LogoHeight")
        .HorizontalAspectRatio = adrLogo("LogoObject1_X_Aspect_Ratio")
        .VerticalAspectRatio = adrLogo("LogoObject1_Y_Aspect_Ratio")
    End With
    
    With typPicPageHeaderInfo
        .Left = adrLogo("LogoObject2Left")
        .Top = adrLogo("LogoObject2Top")
        .Width = adrLogo("LogoWidth")
        .Height = adrLogo("LogoHeight")
        .HorizontalAspectRatio = adrLogo("LogoObject2_X_Aspect_Ratio")
        .VerticalAspectRatio = adrLogo("LogoObject2_Y_Aspect_Ratio")
    End With
    
    Utility.BlobToFile adrLogo.Fields(1), App.Path & "\Logo"
    SetPictureBoxImage picLogo, App.Path & "\Logo"
    
End Sub

Private Sub Form_Resize()
    CRViewer.Height = ScaleHeight
    CRViewer.Width = ScaleWidth
End Sub

Private Sub objPageHeader_format(ByVal pFormattingInfo As Object)
    SetSectionPicture objPageHeader, picLogo, typPicPageHeaderInfo
End Sub

Private Sub objReportHeader_format(ByVal pFormattingInfo As Object)
    SetSectionPicture objReportHeader, picLogo, typPicReportHeaderInfo
End Sub

Private Sub SetSectionPicture(ByRef Section As CRAXDRT.Section, ByRef PictureBox As PictureBox, ByRef ImageInfo As ImageStruct)
    On Error Resume Next
    Dim i As Integer
    For i = 1 To Section.ReportObjects.Count
         If Section.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then
            SetPictureObjectSize Section.ReportObjects(i), ImageInfo
            Set Section.ReportObjects(i).FormattedPicture = PictureBox.Picture
         End If
    Next i
    
End Sub

Private Sub SetPictureObjectSize(ByRef PictureObject As CRAXDRT.OLEObject, ByRef ImageInfo As ImageStruct)
    
    With PictureObject
        .Left = ImageInfo.Left
        .Top = ImageInfo.Top
        .Width = ImageInfo.Width * Screen.TwipsPerPixelX * (ImageInfo.HorizontalAspectRatio / 100)
        .Height = ImageInfo.Height * Screen.TwipsPerPixelY * (ImageInfo.VerticalAspectRatio / 100)
    End With
    
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    CRViewer.Refresh
    Timer1.Enabled = False
End Sub
