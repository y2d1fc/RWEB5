VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum Module
    EditWell = 1    'with BitData
    Cuttings = 2
    WirelineLogging = 4 'RSWC, PSWC, and Logging
    Coring = 8
    MorningReport = 16
    Pressures = 32
    LWD = 64
    Lessons = 128
    Surveys = 256
    Discuss = 512
    REX = 1024
    Document = 2048
    Lookup = 4096
    Security = 8192
    XMLExportImport = 16384
End Enum

Private mstrModuleName As String
Private menmModuleId As Module
'

Public Property Get ModuleId() As Module
    ModuleId = menmModuleId
End Property

Public Property Let ModuleId(ByVal Value As Module)
    menmModuleId = Value
End Property

Public Property Get ModuleName() As String
    ModuleName = mstrModuleName
End Property

Public Property Let ModuleName(ByVal Value As String)
    mstrModuleName = Value
End Property


