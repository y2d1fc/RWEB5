Attribute VB_Name = "modConstants"
Option Explicit

Global Const bIsVersion5_14 As Boolean = False
Global Const bUseLithologyLog As Boolean = False
Global Const bUseInterpretiveLithology As Boolean = False

Global Const DEFAULT_LITHODICTIONARY_FILENAME As String = "default.ltd"

Global Const LESSONS_MODULE_CUTTING As String = "Cutting"
Global Const LESSONS_MODULE_TARGET As String = "Target"
Global Const LESSONS_MODULE_WIRELINE As String = "Wireline"
Global Const LESSONS_MODULE_WELL As String = "Well"
Global Const LESSONS_MODULE_CORING As String = "Coring"
Global Const LESSONS_MODULE_FORMATION As String = "Formation"
Global Const LESSONS_MODULE_CASING As String = "Casing"
Global Const LESSONS_MODULE_ABANDONMENT_PLUG As String = "Abandonment Plug"
Global Const LESSONS_MODULE_LWD As String = "LWD"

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
