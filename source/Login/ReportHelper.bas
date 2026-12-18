Attribute VB_Name = "ReportHelper"
Option Explicit

'Abstract   : Create recordset with structure uses by report
Private Function CreateUserDataStructure() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Fields.Append "UserName", adChar, 16
    adr.Fields.Append "Level", adChar, 15
    adr.Fields.Append "Remark", adChar, 50
    adr.Fields.Append "WindowsUser", adChar, 500
    adr.Fields.Append "CreatedDate", adDate
    adr.Fields.Append "Well", adChar, 50
    adr.Fields.Append "AdminMenu", adBoolean
    adr.Fields.Append "Lookups", adBoolean
    adr.Fields.Append "REXAccess", adBoolean
    adr.Fields.Append "REXTemplateSave", adBoolean
    adr.Fields.Append "PressureViewSave", adBoolean
    adr.Fields.Append "FinalWellReports", adBoolean
    adr.Fields.Append "FWRTemplateSave", adBoolean
    adr.Fields.Append "LessonsReport", adBoolean
    adr.Fields.Append "AddNewWell", adBoolean
    adr.Fields.Append "DeleteWell", adBoolean
    
    adr.Fields.Append "EditWellRead", adBoolean
    adr.Fields.Append "EditWellWrite", adBoolean
    adr.Fields.Append "CuttingsRead", adBoolean
    adr.Fields.Append "CuttingsWrite", adBoolean
    adr.Fields.Append "WirelineLoggingRead", adBoolean
    adr.Fields.Append "WirelineLoggingWrite", adBoolean
    adr.Fields.Append "CoringRead", adBoolean
    adr.Fields.Append "CoringWrite", adBoolean
    adr.Fields.Append "MorningReportRead", adBoolean
    adr.Fields.Append "MorningReportWrite", adBoolean
    adr.Fields.Append "PressuresRead", adBoolean
    adr.Fields.Append "PressuresWrite", adBoolean
    adr.Fields.Append "LWDRead", adBoolean
    adr.Fields.Append "LWDWrite", adBoolean
    adr.Fields.Append "LessonsRead", adBoolean
    adr.Fields.Append "LessonsWrite", adBoolean
    adr.Fields.Append "SurveysRead", adBoolean
    adr.Fields.Append "SurveysWrite", adBoolean
    adr.Fields.Append "DiscussRead", adBoolean
    adr.Fields.Append "DiscussWrite", adBoolean
    adr.Fields.Append "DocumentRead", adBoolean
    adr.Fields.Append "DocumentWrite", adBoolean
    adr.Fields.Append "XMLExportImportRead", adBoolean
    adr.Fields.Append "XMLExportImportWrite", adBoolean
    
    adr.Open
    Set CreateUserDataStructure = adr
    
End Function

Private Function CreateWellSecurityDataStructure() As ADODB.Recordset

    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Fields.Append "UserName", adChar, 16
    adr.Fields.Append "Well", adChar, 50
    adr.Fields.Append "EditWellRead", adBoolean
    adr.Fields.Append "EditWellWrite", adBoolean
    adr.Fields.Append "CuttingsRead", adBoolean
    adr.Fields.Append "CuttingsWrite", adBoolean
    adr.Fields.Append "WirelineLoggingRead", adBoolean
    adr.Fields.Append "WirelineLoggingWrite", adBoolean
    adr.Fields.Append "CoringRead", adBoolean
    adr.Fields.Append "CoringWrite", adBoolean
    adr.Fields.Append "MorningReportRead", adBoolean
    adr.Fields.Append "MorningReportWrite", adBoolean
    adr.Fields.Append "PressuresRead", adBoolean
    adr.Fields.Append "PressuresWrite", adBoolean
    adr.Fields.Append "LWDRead", adBoolean
    adr.Fields.Append "LWDWrite", adBoolean
    adr.Fields.Append "LessonsRead", adBoolean
    adr.Fields.Append "LessonsWrite", adBoolean
    adr.Fields.Append "SurveysRead", adBoolean
    adr.Fields.Append "SurveysWrite", adBoolean
    adr.Fields.Append "DiscussRead", adBoolean
    adr.Fields.Append "DiscussWrite", adBoolean
    adr.Fields.Append "DocumentRead", adBoolean
    adr.Fields.Append "DocumentWrite", adBoolean
    adr.Fields.Append "XMLExportImportRead", adBoolean
    adr.Fields.Append "XMLExportImportWrite", adBoolean
    
    adr.Open
    Set CreateWellSecurityDataStructure = adr
    
End Function

'Abstract   : Convert security data for all users from collection to recordset
Public Function CreateUserData(ByRef Users As clsLoginCol, ByRef WellData As ADODB.Recordset) As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = CreateUserDataStructure()
    
    Dim objModuleCol As clsModuleCol
    Set objModuleCol = New clsModuleCol
    
    Dim objUser As clsLogin, objPermission As clsModuleAccessCol
    For Each objUser In Users
        For Each objPermission In objUser.WellModuleAccess
            adr.AddNew
            adr.Fields("UserName") = objUser.User
            adr.Fields("Level") = objUser.SecurityLevel.LevelName
            adr.Fields("WindowsUser") = GetActiveDirectoryUsers(objUser.ActiveDirectoryUser)
            adr.Fields("Remark") = Trim$(objUser.Remarks)
            adr.Fields("CreatedDate") = objUser.DateCreated
            adr.Fields("AdminMenu") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(AdminMenu)
            adr.Fields("Lookups") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(Lookups)
            adr.Fields("REXAccess") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(REXAccess)
            adr.Fields("REXTemplateSave") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(REXTemplateSave)
            adr.Fields("PressureViewSave") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(PressureTemplateSave)
            adr.Fields("FinalWellReports") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(FWR)
            adr.Fields("FWRTemplateSave") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(FWRTemplateSave)
            adr.Fields("LessonsReport") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(LessonsReport)
            adr.Fields("AddNewWell") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(AddNewWell)
            adr.Fields("DeleteWell") = objUser.UserPermissionAccessCol.GetUserPermissionAccess(DeleteWell)
            If objPermission.WellID <> "" Then
                WellData.Filter = "Well_Id = '" & objPermission.WellID & "'"
                If WellData.RecordCount > 0 Then
                    adr.Fields("Well") = Trim$(WellData.Fields("Well_Name"))  '//TODO: Changet this become well name
                End If
            Else
                adr.Fields("Well") = "Future Wells"
            End If
            adr.Fields("EditWellRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(EditWell))
            adr.Fields("EditWellWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(EditWell))
            adr.Fields("CuttingsRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Cuttings))
            adr.Fields("CuttingsWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Cuttings))
            adr.Fields("WirelineLoggingRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(WirelineLogging))
            adr.Fields("WirelineLoggingWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(WirelineLogging))
            adr.Fields("CoringRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Coring))
            adr.Fields("CoringWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Coring))
            adr.Fields("MorningReportRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(MorningReport))
            adr.Fields("MorningReportWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(MorningReport))
            adr.Fields("PressuresRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Pressures))
            adr.Fields("PressuresWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Pressures))
            adr.Fields("LWDRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(LWD))
            adr.Fields("LWDWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(LWD))
            adr.Fields("LessonsRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Lessons))
            adr.Fields("LessonsWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Lessons))
            adr.Fields("SurveysRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Surveys))
            adr.Fields("SurveysWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Surveys))
            adr.Fields("DiscussRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Discuss))
            adr.Fields("DiscussWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Discuss))
            adr.Fields("DocumentRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Document))
            adr.Fields("DocumentWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Document))
            adr.Fields("XMLExportImportRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(XMLExportImport))
            adr.Fields("XMLExportImportWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(XMLExportImport))
            
            adr.Update
        Next objPermission
    Next objUser
    
    adr.MoveFirst
    Set CreateUserData = adr
    
End Function

Public Function CreateWellSecurityData(ByRef Users As clsLoginCol) As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = CreateWellSecurityDataStructure()
    
    Dim objModuleCol As clsModuleCol
    Set objModuleCol = New clsModuleCol
    
    Dim objUser As clsLogin, objPermission As clsModuleAccessCol
    For Each objUser In Users
        For Each objPermission In objUser.WellModuleAccess
            adr.AddNew
            adr.Fields("UserName") = objPermission.User.User
            adr.Fields("Well") = objPermission.WellID '//TODO: Changet this become well name
            adr.Fields("EditWellRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(EditWell))
            adr.Fields("EditWellWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(EditWell))
            adr.Fields("CuttingsRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Cuttings))
            adr.Fields("CuttingsWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Cuttings))
            adr.Fields("WirelineLoggingRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(WirelineLogging))
            adr.Fields("WirelineLoggingWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(WirelineLogging))
            adr.Fields("CoringRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Coring))
            adr.Fields("CoringWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Coring))
            adr.Fields("MorningReportRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(MorningReport))
            adr.Fields("MorningReportWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(MorningReport))
            adr.Fields("PressuresRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Pressures))
            adr.Fields("PressuresWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Pressures))
            adr.Fields("LWDRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(LWD))
            adr.Fields("LWDWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(LWD))
            adr.Fields("LessonsRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Lessons))
            adr.Fields("LessonsWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Lessons))
            adr.Fields("SurveysRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Surveys))
            adr.Fields("SurveysWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Surveys))
            adr.Fields("DiscussRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Discuss))
            adr.Fields("DiscussWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Discuss))
            adr.Fields("DocumentRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(Document))
            adr.Fields("DocumentWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(Document))
            adr.Fields("XMLExportImportRead") = objPermission.GetModuleReadAccess(objModuleCol.GetModule(XMLExportImport))
            adr.Fields("XMLExportImportWrite") = objPermission.GetModuleWriteAccess(objModuleCol.GetModule(XMLExportImport))
            adr.Update
        Next objPermission
    Next objUser
    
    adr.MoveFirst
    Set CreateWellSecurityData = adr
    
End Function

Private Function GetActiveDirectoryUsers(ByRef ActiveDirectoryUsers As clsADUserCol) As String
        
    If ActiveDirectoryUsers Is Nothing Then
        Exit Function
    End If
    
    Dim obj As clsADUser, str As String
    For Each obj In ActiveDirectoryUsers
        If str <> "" Then
            str = str & ", "
        End If
        str = str & obj.UserName
    Next obj
    
    GetActiveDirectoryUsers = str
    
End Function

Public Function GetLogoData(ByRef ReportName As String) As ADODB.Recordset
    
    Dim sSQL As String
    sSQL = " SELECT      LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
        & "              LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
        & "              LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
        & "  FROM        Logos,LU_Reports " _
        & "  WHERE   Logos.LogoID = LU_Reports.LogoID " _
        & "  AND       ReportName = " & SqlChar(ReportName)
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    adr.Open sSQL, Database.Connection, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set adr.ActiveConnection = Nothing
    Database.CloseConnection
    
    Set GetLogoData = adr
    
End Function

