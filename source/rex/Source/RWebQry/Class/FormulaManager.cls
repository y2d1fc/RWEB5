VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormulaManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private objFormulaDictionary As Dictionary
Private objUnit As Unit


Public Function GetFormula(ByVal key As String)
    If (objFormulaDictionary Is Nothing) Then
        PopulateFormula
    End If
    If (objUnit Is Nothing) Then
        Set objUnit = New Unit
    End If
    
    GetFormula = objFormulaDictionary(key)
End Function

Private Sub PopulateFormula()
    Set objFormulaDictionary = CreateObject("Scripting.Dictionary")
    objFormulaDictionary.Add "FORMULA_1", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,1)"
    objFormulaDictionary.Add "FORMULA_2", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,2)"
    objFormulaDictionary.Add "FORMULA_3", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,3)"
    objFormulaDictionary.Add "FORMULA_4", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,4)"
    objFormulaDictionary.Add "FORMULA_5", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,5)"
    objFormulaDictionary.Add "FORMULA_6", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,6)"
    objFormulaDictionary.Add "FORMULA_7", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,7)"
    objFormulaDictionary.Add "FORMULA_8", "dbo.GetBreakBitGrading(BitRunData.IADC_BitGrade,8)"
    objFormulaDictionary.Add "FORMULA_9", "dbo.GetLithologyMaxPSWC(SWC_Shot_Table.SWCAuto)"
    objFormulaDictionary.Add "FORMULA_10", "dbo.GetDisplayRec(SWC_Shot_Table.Recovery_Length)"
    objFormulaDictionary.Add "FORMULA_11", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,1)"
    objFormulaDictionary.Add "FORMULA_12", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,2)"
    objFormulaDictionary.Add "FORMULA_13", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,3)"
    objFormulaDictionary.Add "FORMULA_14", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,4)"
    objFormulaDictionary.Add "FORMULA_15", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,5)"
    objFormulaDictionary.Add "FORMULA_16", "dbo.GetMudLogData(Morning_Report_Table.HoleID,Morning_Report_Table.Midnight_Depth,6)"
    objFormulaDictionary.Add "FORMULA_17", "dbo.GetLithologyMaxRSWC(tblMcores.MCAuto)"
    objFormulaDictionary.Add "FORMULA_18", "dbo.GetDisplayRec(tblMcores.rec_length)"
    objFormulaDictionary.Add "FORMULA_19", "dbo.GetHours(BitRunData.DateIn,BitRunData.DateOut)"
End Sub

