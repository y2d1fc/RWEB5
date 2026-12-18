VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   525
      Left            =   1770
      TabIndex        =   0
      Top             =   1320
      Width           =   1245
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
'Dim oForm As frmExport
'Dim oFormSuite As frmExportSuite
'Dim bNext As Boolean
'Dim sLogRunID As String

Dim oExport As PDSIExport.StdFunctions

   Set oExport = New PDSIExport.StdFunctions
   
   'oExport.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=DESKTOP02;User ID=sa;Password=sa;Initial Catalog=Conoco_Rig;Data Provider=SQLOLEDB.1"
   oExport.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=Server;User ID=sa;Password=;Initial Catalog=Conoco_Rig;Data Provider=SQLOLEDB.1"
   oExport.HoleID = "{E6CB7A83-5AA3-4AB4-81FF-DB76DE49AA38}" '"{7BEA8059-5CDD-4F35-AAB0-86C716827B20}"
   oExport.WellID = "{62411386-D2E6-4203-9DF2-2B91BAACFB4A}"
   
   oExport.HoleID = "{49308FCF-DB6B-11D5-A285-000039DC3080}"
   oExport.WellID = "{49308FCF-DB6B-11D5-A285-000039DC3080}"   'Binks
   oExport.UserSet = CStr(1)
   
   oExport.HoleID = "{7BEA8059-5CDD-4F35-AAB0-86C716827B20}"  'K-PAX - 1
   oExport.Export 'wzWirelinePressure
   
'   ReleaseObject oExport

Exit Sub

'   Set oFormSuite = New frmExportSuite
'   oFormSuite.Show vbModal, Me
'   bNext = oFormSuite.AllOK
'   sLogRunID = oFormSuite.LoggingRunID
'   Set oFormSuite = Nothing
'
'   If Not bNext Then
'      Exit Sub
'   End If
'
'   Set oForm = New frmExport
'
'
'   oForm.sTableName = "Wireline_Pressure_Data_Table"
'   oForm.sKeyField = "WRAuto"
'   'oForm.sKeyValue = SqlChar(frmWLPressureHeader.lCurrentLoggingRun)
'   oForm.sKeyValue = SqlChar(sLogRunID)
'
'   With oForm.DepthColumns
'      .Add "Pretest_Depth_MD"
'      .Add "Programmed_Depth_MD"
'      .Add "Pretest_Depth_TVDSS"
'      .Add "Programmed_Depth_TVDSS"
'   End With
'
'   With oForm.AvailableExportColumns
'      .Add "Hydrostatic_before_psia"
'      .Add "Hydrostatic_before_psig"
'      .Add "Draw_Down_Volume"
'      .Add "IFP_psia"
'      .Add "FFP_psia"
'      .Add "ISIP_psia"
'      .Add "FSIP_psia"
'      .Add "Gauge_Temperature"
'      .Add "ISIP_psia"
'      .Add "Hydrostatic_after_psia"
'      .Add "Hydrostatic_after_psig"
'      .Add "Comments"
'      .Add "Gas_Point"
'      .Add "Water_Point"
'      .Add "Outlier_Point"
'
'   End With
'
'   oForm.Caption = "Export Wireline Pressure Data"
'   'Load oForm
'
'   oForm.Show vbModal, Me
'   Set oForm = Nothing
'
'   Exit Sub

End Sub
