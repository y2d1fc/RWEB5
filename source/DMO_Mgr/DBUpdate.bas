Attribute VB_Name = "DBUpdate"
Option Explicit

Private Const ERROR_BASE As Long = 0
Private Const ERROR_SOURCE As String = "Database updater"
Private Const LAST_SUPPORTED_RWEB5_MAJOR_VERSION As Byte = 5
Private Const LAST_SUPPORTED_RWEB510_MINOR_VERSION As Byte = 10

'AS-20160109: if no client using MSDE or SQL2000, then set this line below to TRUE
Private Const SUPPORT_SQL2005_LATER_ONLY As Boolean = True

'Abstract : Upgrade database structure to version 5.11
'           and also Upgrade database structure to version 5.12 and 5.12 ... by Arnold
Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
    
    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    modMain.AddToStatus ("-- Upgrading from current Version: " & ver.Major & "." & ver.Minor & "." & ver.Build & " --")
    
    If ver.Major < LAST_SUPPORTED_RWEB5_MAJOR_VERSION Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "This utility can only update R-WEB database from version 5.10.x"
    End If
    
    If ver.Major = LAST_SUPPORTED_RWEB5_MAJOR_VERSION Then
        If ver.Minor < LAST_SUPPORTED_RWEB510_MINOR_VERSION Then
            Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "This utility can only update R-WEB database from version 5.10.x"
        End If
    End If
    
'    CheckDatabaseCompatibilityLevel Server, Database
    
    If ver.Major = LAST_SUPPORTED_RWEB5_MAJOR_VERSION Then
        If ver.Minor = LAST_SUPPORTED_RWEB510_MINOR_VERSION Then
        'upgrade to rweb 5.11 until 5.14.0
            DBUpdateTo5_11.UpgradeDatabase Server, Database
            DBUpdateTo5_11_1.UpgradeDatabase Server, Database
            DBUpdateTo5_11_2.UpgradeDatabase Server, Database
            DBUpdateTo5_11_3.UpgradeDatabase Server, Database
            DBUpdateTo5_11_4.UpgradeDatabase Server, Database
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
        ElseIf ver.Minor = 11 Then
          If ver.Build = 0 Then
            'upgrade from RWeb 5.11.0 to 5.14.0
            DBUpdateTo5_11_1.UpgradeDatabase Server, Database
            DBUpdateTo5_11_2.UpgradeDatabase Server, Database
            DBUpdateTo5_11_3.UpgradeDatabase Server, Database
            DBUpdateTo5_11_4.UpgradeDatabase Server, Database
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          ElseIf ver.Build = 1 Then
            'upgrade from RWeb 5.11.1 to 5.14.0
            DBUpdateTo5_11_2.UpgradeDatabase Server, Database
            DBUpdateTo5_11_3.UpgradeDatabase Server, Database
            DBUpdateTo5_11_4.UpgradeDatabase Server, Database
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          ElseIf ver.Build = 2 Then
            'upgrade from RWeb 5.11.2 to 5.14.0
            DBUpdateTo5_11_3.UpgradeDatabase Server, Database
            DBUpdateTo5_11_4.UpgradeDatabase Server, Database
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          ElseIf ver.Build = 3 Then
            'upgrade from RWeb 5.11.3 to 5.14.0
            DBUpdateTo5_11_4.UpgradeDatabase Server, Database
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here laterlater
          ElseIf ver.Build = 4 Then
            'upgrade from RWeb 5.11.4 to 5.14.0
            DBUpdateTo5_12_1.UpgradeDatabase Server, Database '//ARS 20110905
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          End If
        ElseIf ver.Minor = 12 Then
          If ver.Build = 1 Or ver.Build = 2 Then    'upgrade 5.12.1 and 5.12.2
            'upgrade from RWeb 5.12.1 and 5.12.2 to 5.14.0
            DBUpdateTo5_13_0.UpgradeDatabase Server, Database '//ARS 20120702
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          End If
        ElseIf ver.Minor = 13 Then
          If ver.Build = 0 Then
            'upgrade from RWeb 5.13.0 to 5.14.0
            DBUpdateTo5_14_0.UpgradeDatabase Server, Database '//ARS 20130203
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          End If
        ElseIf ver.Minor = 14 Then
          If ver.Build = 0 Or ver.Build = 1 Or ver.Build = 2 Or ver.Build = 3 Then
            'upgrade from RWeb 5.13.0 to 5.14.0
            DBUpdateTo5_15_0.UpgradeDatabase Server, Database '//ARS 20140509
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
            'TODO: Add RWeb 5.14.1 upgrade here later
          End If
        ElseIf ver.Minor = 15 Then
          'modMain.AddToStatus ("Path: " + App.path)
          If ver.Build = 0 Then
            DBUpdateTo5_15_1.UpgradeDatabase Server, Database '//ARS 20140906
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 1 Then
            DBUpdateTo5_15_2.UpgradeDatabase Server, Database '//ARS 20150302
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 2 Then
            DBUpdateTo5_16_1.UpgradeDatabase Server, Database '//ARS 20150818
            DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          End If
        ElseIf ver.Minor = 17 Then
          If ver.Build = 1 Then
            DBUpdateTo5_18_1.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          End If
        ElseIf ver.Minor = 18 Then
          If ver.Build = 1 Then
            DBUpdateTo5_18_2.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 2 Then
            DBUpdateTo5_18_3.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 3 Then
            DBUpdateTo5_18_4.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 4 Then
            DBUpdateTo5_18_5.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 5 Then
            DBUpdateTo5_18_6.UpgradeDatabase Server, Database '//YFC 20220901
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 6 Then
            DBUpdateTo5_18_7.UpgradeDatabase Server, Database
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 7 Then
            DBUpdateTo5_18_8.UpgradeDatabase Server, Database
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 8 Then
            DBUpdateTo5_18_9.UpgradeDatabase Server, Database '//ADD YFC 20251001 ==UnOrganic and Update Type Field PumpStatus and Inner Barel
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 9 Then
            DBUpdateTo5_18_10.UpgradeDatabase Server, Database '//ADD YFC 20260121 ==Add Field DateCreate in Table Well Target Polygon
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 10 Then
            DBUpdateTo5_19_0.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add View All Run (From Wireline and LWD) For PE
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          End If
        ElseIf ver.Minor = 19 Then
          If ver.Build = 0 Then
            DBUpdateTo5_19_1.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Actual_Midnite, Actual_6AM
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          ElseIf ver.Build = 1 Then
            DBUpdateTo5_19_2.UpgradeDatabase Server, Database '//ADD YFC 20260506 ==Add Field XLabel, XFont, XShowLabel etc
          End If
 'REMARK DIPINDAHKAN KE ATAS BUILD 5.15
'            ElseIf ver.Minor = 16 Then
'          If ver.Build = 0 Or ver.Build = 1 Then
'           'upgrade from RWeb 5.16.1 to 5.17.1
'           DBUpdateTo5_17_1.UpgradeDatabase Server, Database '//YFC 20210715
'           'upgrade from RWeb 5.16.1 to 5.17.1
'          End If
        End If
    End If
    
    
    
End Sub

Private Sub CheckDatabaseCompatibilityLevel(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
   If NeedToChangeCompatibilityLevel(Server, Database) Then
      SetPublisherCompatibilityLevel Server, Database
   End If
End Sub

Private Function NeedToChangeCompatibilityLevel(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2) As Boolean
Dim sSQL As String
Dim adc As ADODB.Connection
Dim adr As ADODB.Recordset

   If Not SUPPORT_SQL2005_LATER_ONLY Then Exit Function
   
   sSQL = "SELECT compatibility_level FROM sys.databases WHERE name = '" & Database.Name & "'"
   
   Set adc = CreateADOConnection(Server, Database)
   
   Set adr = adc.Execute(sSQL)
   
   If Not (adr.BOF Or adr.EOF) Then
      If adr(0) < 90 Then
         NeedToChangeCompatibilityLevel = True
      End If
   End If
      
End Function

Private Sub SetPublisherCompatibilityLevel(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
'AS-20160109 change publisher compatibility level to sql 2005
Dim sSQL As String
Dim adc As ADODB.Connection

   If Not SUPPORT_SQL2005_LATER_ONLY Then Exit Sub

   sSQL = "exec sp_changemergepublication @publication= N'@@publisherName'"
   sSQL = sSQL & ", @property= N'publication_compatibility_level'"
   sSQL = sSQL & ", @value= N'90RTM'"
   sSQL = sSQL & ", @force_invalidate_snapshot = 1"
   sSQL = sSQL & ", @force_reinit_subscription = 0;"
   'sSQL = vbNewLine & "GO"
   
   'NOTE:
   'force_reinit_subscription must be set to 1 or not??
   
   'TODO:
   'execute sSql here...
   Set adc = CreateADOConnection(Server, Database)
   adc.Execute sSQL
End Sub


