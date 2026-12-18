VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModuleCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mcolModules As Collection

Public Property Get Item(vntIndexKey As Variant) As clsModule
    Set Item = mcolModules(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcolModules.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcolModules.[_NewEnum]
End Property

Private Sub Class_Initialize()
    
    'creates the collection when this class is created
    Set mcolModules = New Collection
    AddModule CreateModule(EditWell, "Edit Well")
    AddModule CreateModule(Cuttings, "Cuttings")
    AddModule CreateModule(WirelineLogging, "Logging")
    AddModule CreateModule(Coring, "Coring")
    AddModule CreateModule(MorningReport, "6 AM")
    AddModule CreateModule(Pressures, "Pressures")
    AddModule CreateModule(LWD, "LWD")
    AddModule CreateModule(Lessons, "Lessons")
    AddModule CreateModule(Surveys, "Surveys")
    AddModule CreateModule(Discuss, "Discuss")
    'AddModule CreateModule(REX, "REX")
    AddModule CreateModule(Document, "Document")
    'AddModule CreateModule(Lookup, "Lookup")
    'AddModule CreateModule(Security, "Security")
    AddModule CreateModule(XMLExportImport, "XML Export/Import")
            
End Sub

Private Sub Class_Terminate()
    
    'destroys collection when this class is terminated
    Set mcolModules = Nothing
    
End Sub

'Abstract   : Create one instance of clsModule for given Id and name.
Private Function CreateModule(ByVal ModuleId As Module, ByVal ModuleName As String) As clsModule
    
    Dim objModule As clsModule
    Set objModule = New clsModule
    objModule.ModuleId = ModuleId
    objModule.ModuleName = ModuleName
    
    'return
    Set CreateModule = objModule
    
End Function

Private Sub AddModule(ByRef Module As clsModule)
    
    mcolModules.Add Module, Module.ModuleName
    
End Sub

Public Function GetModule(ByVal Module As Module) As clsModule
    
    Dim objModule As clsModule
    For Each objModule In mcolModules
        If objModule.ModuleId = Module Then
            Set GetModule = objModule
        End If
    Next objModule
    
End Function
