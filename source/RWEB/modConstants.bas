Attribute VB_Name = "modConstants"
Option Explicit

'modification note:
'AS-20130405: add Lithology and Deviation Log in Well Sketch
'AS-20130713: add Interpretive Lithology in Well Sketch
'AS-20140514: add FTIR log in Well Sketch
'AS-20140526: add Slot Reference in Platform/Slot form.
'              . Only 1 Reference OR Primary Slot allowed in a Platform
'              . Reference IS NOT a Slot, so cannot be attached in Well
'              . Reference is for Plotting only. this is (0,0) location in plot.
'              . Reference will be saved with Name='REFERENCE' and Number=-1

Global Const bIsVersion5_14 As Boolean = True
Global Const bIsVersion5_15 As Boolean = True   'AS-20140514
Global Const bUseLithologyLog As Boolean = True
Global Const bUseInterpretiveLithology As Boolean = True
Global Const bUseFTIRLog As Boolean = True   'AS-20140514
Global Const bUseSlotReference As Boolean = True   'AS-20140526

Global Const DEFAULT_LITHODICTIONARY_FILENAME As String = "default.ltd" 'ARS-20130405

Global Const LESSONS_MODULE_CUTTING As String = "Cutting"
Global Const LESSONS_MODULE_TARGET As String = "Target"
Global Const LESSONS_MODULE_WIRELINE As String = "Wireline"
Global Const LESSONS_MODULE_WELL As String = "Well"
Global Const LESSONS_MODULE_CORING As String = "Coring"
Global Const LESSONS_MODULE_FORMATION As String = "Formation"
Global Const LESSONS_MODULE_CASING As String = "Casing"
Global Const LESSONS_MODULE_ABANDONMENT_PLUG As String = "Abandonment Plug"
Global Const LESSONS_MODULE_LWD As String = "LWD"

'YFC20251003 Add Const Variable untuk Flag Source Data dari LWD atau Wireline
Global Const SWIRELINE As String = "WIRELINEP"
Global Const SLWD As String = "LWDP"
Global Const SALL As String = "ALL"

Enum LessonsModuleEnum
   LME_ALL = 0
   LME_CUTTING = 1
   LME_TARGET = 2
   LME_WIRELINE = 3
   LME_WELL = 4
   LME_CORING = 5
   LME_FORMATION = 6
   LME_CASING = 7
   LME_ABANDONMENT_PLUG = 8
   LME_LWD = 9
End Enum
