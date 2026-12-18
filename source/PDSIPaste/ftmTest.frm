VERSION 5.00
Begin VB.Form ftmTest 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Paste Test"
   ClientHeight    =   5220
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6930
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   6930
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Paste Pressures"
      Height          =   765
      Left            =   2730
      TabIndex        =   0
      Top             =   1620
      Width           =   1575
   End
End
Attribute VB_Name = "ftmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()

Dim oPaste As PDSIPaste.StdFunctions

   Screen.MousePointer = vbHourglass
   
   Set oPaste = New PDSIPaste.StdFunctions
   oPaste.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=DESKTOP02;User ID=RWEB_Login;Password=power;Initial Catalog=RWEB_JKT;Data Provider=SQLOLEDB"
   oPaste.HoleID = "{674F6A02-6335-45B0-8E86-0B8BD6972811}"
   oPaste.PasteCaption = "Pressure Data"
   oPaste.UnitStr = "ImperialUnits_Id"
   oPaste.WellID = "{A7BC1442-49E6-44AC-BB36-34E92E061E3E}"
   
   oPaste.DataTable = "Wireline_Pressure_Data_Table"
   'oPaste.PKeyID = ""
   oPaste.PKeyName = "WPDAuto"
   oPaste.FKeyID = "{53A2B8F1-FE73-411A-970A-6848FAD3265D}"
   oPaste.FKeyName = "WRAuto"
   
   oPaste.InitGlobals
   
   'Fill data array
   With oPaste
      .AddColumnDef "Pretest_Number", "Pretest Number", False, False, False
      .AddColumnDef "Programmed_Number", "Prog. Number", False, False, False
      .AddColumnDef "Mini_pretest_Number", "Mini Pretest Number", False, False, True, 5
      .AddColumnDef "Pretest_Depth_MD", "Pretest Depth (x {MD})", True, False, False
      .AddColumnDef "Programmed_Depth_MD", "Prog. Depth (x {MD})", True, False, False
      .AddColumnDef "Pretest_Depth_TVDSS", "Pretest Depth (x {TVDxx})", True, False, False
      .AddColumnDef "Programmed_depth_TVDSS", "Prog. Depth (x {TVDxx})", True, False, False
      .AddColumnDef "Set_Time", "Set Time", False, True, False
      .AddColumnDef "Hydrostatic_before_psia", "Hydrostatic Before (x{a})", True, False, False
      .AddColumnDef "Hydrostatic_Before_psig", "Hydrostatic Before (x{g})", True, False, False
      .AddColumnDef "Start_DD_Time", "Start Draw Down Time", False, True, False
      .AddColumnDef "Draw_Down_Volume", "Draw Down Volume (x)", True, False, False
      .AddColumnDef "IFP_psia", "IFP (x{a})", True, False, False
      .AddColumnDef "Time_Fill_up", "Time Fill Up", False, True, False
      .AddColumnDef "FFP_psia", "FFP (x{a})", True, False, False
      .AddColumnDef "ISIP_psia", "ISIP (x{a})", True, False, False
      .AddColumnDef "Start_Shut_in_Time", "Start Shut in Time", False, True, False
      .AddColumnDef "FSIP_psia", "FSIP (x{a})", True, False, False
      .AddColumnDef "End_Shut_in_Time", "End Shut in Time", False, True, False
      .AddColumnDef "Gauge_Temperature", "Gauge Temp. (x)", True, False, False
      .AddColumnDef "Hydrostatic_After_psia", "Hydrostatic After (x{a})", True, False, False
      .AddColumnDef "Hydrostatic_After_psig", "Hydrostatic After (x{g})", True, False, False
      .AddColumnDef "Mobility", "Mobility (x)", True, False, False
      .AddColumnDef "Comments", "Comments", False, False, True, 0
      .AddColumnDef "Sample_Taken", "Sample Taken", False, False, False, bIsBool:=True
      .AddColumnDef "Gas_Point", "Gas Point", False, False, False, bIsBool:=True
      .AddColumnDef "Oil_Point", "Oil Point", False, False, False, bIsBool:=True
      .AddColumnDef "Water_Point", "Water Point", False, False, False, bIsBool:=True
      .AddColumnDef "Outlier_Point", "Outlier Point", False, False, False, bIsBool:=True
      .AddColumnDef "Start_Pumpout_Time", "Start Pumpout Time", False, True, False
      .AddColumnDef "End_Pumpout_Time", "End Pumpout Time", False, True, False
      .AddColumnDef "Minimum_Pressure_psia", "Minimum Pressure (x{a})", True, False, False
      .AddColumnDef "Volume_Pumped", "Volume Pumped (x)", True, False, False
      .AddColumnDef "OFA_Colour", "OFA Colour", False, False, True, 1
      .AddColumnDef "OFA_Fluid_Type", "OFA Fluid Type", False, False, True, 1
      .AddColumnDef "Resistivity_Initial", "Resistivity Initial (x)", True, False, False
      .AddColumnDef "Resistivity_End", "Resistivity End (x)", True, False, False
      .AddColumnDef "Variable_Throttle", "Variable Throttle", False, False, False, bIsBool:=True
      .AddColumnDef "Throttle_setting", "Throttle Setting", False, False, False
      .AddColumnDef "Open_To_Chamber_Time", "Open To Chamber Time", False, True, False
      .AddColumnDef "Seal_Chamber_Time", "Seal Chamber Time", False, True, False
   End With
   
'   Me.Width = mdiGeois.Width * 0.9
'   Me.Height = mdiGeois.Height * 0.9
   oPaste.InitFormSize 15000, 6000
   
   oPaste.Paste

   Screen.MousePointer = vbDefault

End Sub
