VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TemplateManagerInterface"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Public Function GetRootContents() As Collection

End Function

Public Function LoadView(ByVal Template As Template, Optional ByRef XMLTemplate As String) As View

End Function

Public Sub DeleteTemplate(ByVal Template As Template)

End Sub

Public Sub SaveTemplate(ByVal Template As Template)
    
End Sub

Public Sub SaveGroup(ByRef Group As TemplateGroup)
    
End Sub

Public Sub DeleteGroup(ByVal Group As TemplateGroup)

End Sub

Public Function GetTemplateGroupContents(ByVal Group As TemplateGroup) As Collection

End Function

Public Sub SaveView(ByRef View As View, ByRef Template As Template)

End Sub

Public Function GetTemplateByID(ByVal TemplateID As String) As Template

End Function

Public Function GetTemplateGroupByID(ByVal TemplateGroupID As String) As TemplateGroup

End Function

Public Sub ExportTemplateToFile(ByVal Template As Template, ByVal FileName As String)
    
End Sub

Public Function ImportTemplateFromFile(ByVal FileName As String, Optional ByVal TemplateGroupID As String = "", Optional ByVal InsertToDatabase As Boolean = True) As Template
    
End Function
