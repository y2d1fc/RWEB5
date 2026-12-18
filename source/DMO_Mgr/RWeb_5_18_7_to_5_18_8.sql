-- ============================================================================================
-- WARNING! 
-- Please make sure to select right database before running this script
-- ============================================================================================

SET QUOTED_IDENTIFIER ON
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE
SET ARITHABORT ON
SET NUMERIC_ROUNDABORT OFF
SET CONCAT_NULL_YIELDS_NULL ON
SET ANSI_NULLS ON
SET ANSI_PADDING ON
SET ANSI_WARNINGS ON
SET NOCOUNT ON

-- ============================================================================================
									BEGIN TRANSACTION
-- ============================================================================================

-----------------------------------------------------------
--Get database publisher status
-----------------------------------------------------------
declare @isPublisher bit
declare	@newDBVer_Major int set @newDBVer_Major = 5
declare	@newDBVer_Minor int set @newDBVer_Minor = 18
declare	@newDBVer_Build int set @newDBVer_Build = 8


set @isPublisher = 0
if OBJECT_ID('sysreplservers') is not null
	set @isPublisher = 1


-----------------------------------------------------------
--Updating RWeb Version
-----------------------------------------------------------
if exists (select name from sysobjects where name = 'tblAdmin')
begin
	update tblAdmin set 
		DBVer_major = @newDBVer_Major, 
		DBVer_minor = @newDBVer_Minor, 
		DBVer_Build = @newDBVer_Build 
	where 
		DBVer_major = 5 
		and DBVer_Minor = 18 
		and ( DBVer_Build = 7)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


--Query
if not exists (select QRY_TEMPLATEID from QUERY_TEMPLATES where QRY_TEMPLATEID = '6380FBC4-A8BE-43A9-B3E2-675F41A4BFA0')
begin
	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('6380FBC4-A8BE-43A9-B3E2-675F41A4BFA0',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Planned Depth',	'TDC',	'CSV (Comma delimited)',	'Data Of TDC Planned Depth',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Planned_Depth</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())

	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('BF26997B-3D7C-46C5-8E2B-7D1CC32EA532',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Actual Depth',	'TDC',	'CSV (Comma delimited)',	'Data of TDC Actual Depth',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Actual_Depth</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())

	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('33FCF985-91B8-4B87-8C5D-8DF643CDA7AD',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Actual Depth 6AM',	'TDC',	'CSV (Comma delimited)',	'Data of TDC Actual Depth 6AM',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Actual_Depth_6AM</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())

	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('DC1DBAA4-6EBE-4BB4-8856-B4DC7E009023',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Actual Depth WellDates',	'TDC',	'CSV (Comma delimited)',	'Data of TDC Actual Depth WellDates',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Actual_Depth_WellDates</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())

	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('5161A8A3-4377-4DB5-81E4-D394D21BD455',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Actual Cost',	'TDC',	'CSV (Comma delimited)',	'Data of TDC Actual Cost',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Actual_Cost</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())

	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('1D73B2D6-9215-4926-80F3-FD3E70AD5484',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'TDC Planned Cost',	'TDC',	'CSV (Comma delimited)',	'Data of TDC Planned Cost',	0,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Microsoft Excel</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Planned_Cost</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><GRAPH/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',  	'QueryTemplate',	'EB7773D3-B17D-11D5-A285-000039DC3080', GETDATE(),	'EB7773D3-B17D-11D5-A285-000039DC3080',	GETDATE())
end 

--Table
if not exists (select TABLE_ID from Table_names where TABLE_ID = 'F497B166-D836-40E6-AEEC-0DA1349228DD')
begin
	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('F497B166-D836-40E6-AEEC-0DA1349228DD',	'Well_Planning',	'Planned_Depth',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('8263B15F-A677-48EE-8D63-4E157D8A1FDB',	'Well_Planning_Cost',	'Planned_Cost',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('053C2E99-5A1E-414E-9F1B-24479C962C3E',	'Well_Table',	'Actual_Depth_WellDates',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('62B4A609-0CC4-4CD5-9770-384B55544EAA',	'Morning_Report_Table',	'Actual_Depth_6AM',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('35F89DBC-6AAD-484F-B235-4489F94E887D',	'Well_Planning_Cost',	'Actual_Cost',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	'Well_Planning',	'Actual_Depth',	NULL,	'',	'',	getdate(), getdate() )
end

--field well planning -- Planned Depth
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = 'F497B166-D836-40E6-AEEC-0DA1349228DD')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'Comment',	'Comment',	NULL,	8,	0,	0,	                    	'','TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'Depth',	'Depth',	NULL,	5,	105,	0,	                    	'','TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'Duration',	'Duration',	NULL,	5,	0,	0,	                    	'','TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'FromDate',	'FromDate',	NULL,	4,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8DACA6D3-3AD2-41F3-B5DE-D1C855690551',	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'HoleId',	'HoleId',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'IsActual',	'IsActual',	NULL,	6,	0,	0,	'',                    	'TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'IsHidden',	'IsHidden',	NULL,	6,	0,	0,'',	                    	'TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'Seq',	'Seq',	NULL,	2,	0,	0,	'',                    	'TDC/Planned Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'ToDate',	'ToDate',	NULL,	4,	0,	1, '',	''                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'F497B166-D836-40E6-AEEC-0DA1349228DD',	0,	'WPLAuto',	'WPLAuto',	NULL,	7,	0,	1, '', ''	                    		,	getdate(),	getdate())
end

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'8DACA6D3-3AD2-41F3-B5DE-D1C855690551',	NULL)

--Well_Planning_Cost -- Planned Cost
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = '8263B15F-A677-48EE-8D63-4E157D8A1FDB')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'Activity',	'Activity',	NULL,	1,	0,	0,	'',                    	'TDC/Planned Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'Comment',	'Comment',	NULL,	1,	0,	0, '',	                    	'TDC/Planned Cost'	,	getdate(),	getdate())
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'Cost',	'Cost',	NULL,	5,	0,	0,	    '',                	'TDC/Planned Cost',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'Duration',	'Duration',	NULL,	5,	0,	0,	'',                    	'TDC/Planned Cost',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'FromDate',	'FromDate',	NULL,	4,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5263D601-63F9-41F4-A1F1-9DE98682A892',	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'HoleId',	'HoleId',	NULL,	7,	0,	1,	                    	''	,''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'IsActual',	'IsActual',	NULL,	6,	0,	0,	'',                    	'TDC/Planned Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'IsHidden',	'IsHidden',	NULL,	6,	0,	0,	                    '',	'TDC/Planned Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'MRAuto',	'MRAuto',	NULL,	7,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'Seq',	'Seq',	NULL,	2,	0,	0,	'',                    	'TDC/Planned Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'ToDate',	'ToDate',	NULL,	4,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'8263B15F-A677-48EE-8D63-4E157D8A1FDB',	0,	'WPCAuto',	'WPCAuto',	NULL,	7,	0,	1,	                    		'',''	,	getdate(),	getdate())
end

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'5263D601-63F9-41F4-A1F1-9DE98682A892',	NULL)

--well table
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = '053C2E99-5A1E-414E-9F1B-24479C962C3E')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'AFE_Amount',	'AFE Amount',	NULL,	3,	0,	1, '', ''	                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'AFE_EndOfWell',	'AFE EndOfWell',	NULL,	4,	0,	1,	                    		'',''	                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'API',	'API',	NULL,	1,	0,	1,	                    		'',''	                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'ArchiveFlag',	'ArchiveFlag',	NULL,	6,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Basin',	'Basin',	NULL,	1,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Contract_Operator',	'Contract Operator',	NULL,	1,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'ContractorTypeLinkID',	'ContractorTypeLinkID',	NULL,	7,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Cost_Code',	'Cost Code',	NULL,	1,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Country_ID',	'Country ID',	NULL,	1,	0,	1,	                    		'','',	                    			getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'County',	'County',	NULL,	1,	0,	1,	                    		'','',	                    			getdate(),	getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'DataSourceID',	'DataSourceID',	NULL,	7,	0,	1,	                    		'',''	                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Date_Finished',	'Date Finished',	NULL,	4,	0,	0, '',	                    	'TDC/Actual Depth WellDates'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Date_off_Location',	'Date off Location',	NULL,	4,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Date_on_Location',	'Date on Location',	NULL,	4,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Date_TD_Reached',	'Date TD Reached',	NULL,	4,	0,	0, '',	                    	'TDC/Actual Depth WellDates'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'DateOffContract',	'DateOffContract',	NULL,	4,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'DateOnContract',	'DateOnContract',	NULL,	4,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Datum_ID',	'Datum ID',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Drilling_Summary',	'Drilling Summary',	NULL,	8,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Easting',	'Easting',	NULL,	5,	0,	1,	                    		'','',	getdate(),	getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Ellipsoid_ID',	'Ellipsoid ID',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Field',	'Field',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Geological_Summary',	'Geological Summary',	NULL,	8,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'GL_Elevation',	'GL Elevation',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'IsBatchDrilling',	'IsBatchDrilling',	NULL,	6,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Lat_Deg',	'Lat Deg',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Lat_Min',	'Lat Min',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Lat_Sec',	'Lat Sec',	NULL,	5,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Licence_Number',	'Licence Number',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Location',	'Location',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Logger_TD',	'Logger TD',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Logger_TVDSS',	'Logger TVDSS',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Long_Deg',	'Long Deg',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Long_Min',	'Long Min',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Long_Sec',	'Long Sec',	NULL,	5,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Northing',	'Northing',	NULL,	5,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'OffShore',	'OffShore',	NULL,	6,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'OtherComments',	'OtherComments',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'PA_or_Complete',	'PA or Complete',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Permanent_Datum',	'Permanent Datum',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Permit',	'Permit',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Planned_TD',	'Planned TD',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Planned_TVDSS',	'Planned TVDSS',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Platform_ID',	'Platform ID',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Play_Type',	'Play Type',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Plugback_TD_MD',	'Plugback TD MD',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Post_Drill_TD',	'Post Drill TD',	NULL,	5,	105,	0,	'',                    	'TDC/Actual Depth WellDates',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Post_Drill_TVDSS',	'Post Drill TVDSS',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'PostDrilling_Cost',	'PostDrilling Cost',	NULL,	3,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'PreDrilling_Cost',	'PreDrilling Cost',	NULL,	3,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0, 'Primary_Objective',	'Primary Objective',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('693ECE65-99EC-4F24-A615-23B3D47DCFA9',	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Project_ID',	'Project ID',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Province',	'Province',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'PurposeID',	'PurposeID',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'QC_Flag',	'QC Flag',	NULL,	6,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Rig_KB_above_Datum',	'Rig KB above Datum',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Rig_Name',	'Rig Name',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Rig_RT_above_Datum',	'Rig RT above Datum',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Rig_Type',	'Rig Type',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Secondary_Objective',	'Secondary Objective',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Seismic_Reference',	'Seismic Reference',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('E4640CB7-D60D-4792-821F-8643BBD9A3FB',	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Seq',	'Seq',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Slot_ID',	'Slot ID',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Spud_Date',	'Spud Date',	NULL,	4,	0,	0,	                    '',	'TDC/Actual Depth WellDates'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'State',	'State',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'StatusID',	'StatusID',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Total_Days_from_Spud',	'Total Days from Spud',	NULL,	3,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Total_Days_on_Well',	'Total Days on Well',	NULL,	3,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'UTM_Zone',	'UTM Zone',	NULL,	2,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'UWI',	'UWI',	NULL,	1,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Water_Depth',	'Water Depth',	NULL,	5,	105,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'WEAuto',	'WEAuto',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'053C2E99-5A1E-414E-9F1B-24479C962C3E',	0,	'Well',	'Well',	NULL,	1,	0,	0,	'',                    	'TDC/Actual Depth WellDates'	,	getdate(),	getdate())
end

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'E4640CB7-D60D-4792-821F-8643BBD9A3FB',	'BB4F322A-75F5-46BF-8948-A7C9E2EFFD5D',	NULL)	

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'13949D15-F22C-4EFE-B4E6-DD16011C2209',	'693ECE65-99EC-4F24-A615-23B3D47DCFA9',	NULL)	


--Morning Report Table
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = '62B4A609-0CC4-4CD5-9770-384B55544EAA')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Daily_Total_Cost',	'Daily Total Cost',	NULL,	3,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Midnight_TVDRT',	'Midnight TVDRT',	NULL,	5,	105,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Biostratigraphy',	'Biostratigraphy',	NULL,	8,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Water_pc',	'Water pc',	NULL,	5,	32,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'LastSurveyIncLination',	'LastSurveyIncLination',	NULL,	5,	165,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Mud_Type',	'Mud Type',	NULL,	1,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Mudlogging',	'Mudlogging',	NULL,	8,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0, 'LastSurveyDepth',	'LastSurveyDepth',	NULL,	5,	105,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Electrical_Stability',	'Electrical Stability',	NULL,	5,	258,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Report_Date',	'Report Date',	NULL,	4,	0,	0,	'',                    	'TDC/Actual Depth 6AM'		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Water_Phase_Sal',	'Water Phase Sal',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'pH',	'pH',	NULL,	5,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Wireline_Data',	'Wireline Data',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Oil_pc',	'Oil pc',	NULL,	5,	32,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Lag_Depth',	'Lag Depth',	NULL,	5,	105,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Remarks',	'Remarks',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'ECD_Shoe',	'ECD Shoe',	NULL,	5,	48,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Chlorides',	'Chlorides',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rmc_Temp',	'Rmc Temp',	NULL,	5,	225,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Dxc',	'Dxc',	NULL,	1,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Six_am_Depth',	'Six am Depth',	NULL,	5,	105,	0,	'',                    	'TDC/Actual Depth 6AM'		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Alkalinity',	'Alkalinity',	NULL,	5,	242,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Viscosity',	'Viscosity',	NULL,	5,	82,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Current_TVD',	'Current TVD',	NULL,	5,	105,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Current_Operation',	'Current Operation',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Fluid_Loss',	'Fluid Loss',	NULL,	5,	82,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rmc',	'Rmc',	NULL,	5,	65,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'HTHP_Flag',	'HTHP Flag',	NULL,	6,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Sample_Data',	'Sample Data',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Pore_Pressure',	'Pore Pressure',	NULL,	5,	48,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rmf',	'Rmf',	NULL,	5,	65,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Mud_Weight',	'Mud Weight',	NULL,	5,	48,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Bit_Size',	'Bit Size',	NULL,	5,	50,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'PV',	'PV',	NULL,	5,	240,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'YP',	'YP',	NULL,	5,	220,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Solids_pc',	'Solids pc',	NULL,	5,	28,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,		'Ester_Water_Ratio',	'Ester Water Ratio',	NULL,	1,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rmf_Temp',	'Rmf Temp',	NULL,	5,	225,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Type',	'Type',	NULL,	1,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Calcimetry',	'Calcimetry',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Formation_Pressure',	'Formation Pressure',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Daily_Cost',	'Daily Cost',	NULL,	3,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Seq',	'Seq',	NULL,	2,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'H24_Summary',	'H24 Summary',	NULL,	8,	0,	1	,                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rm',	'Rm',	NULL,	5,	65,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Rm_Temp',	'Rm Temp',	NULL,	5,	225,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'MWD_Data',	'MWD Data',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'ECD_TD',	'ECD TD',	NULL,	5,	48,	1,	                '',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'LCM',	'LCM',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'KCL_pc',	'KCL pc',	NULL,	5,	28,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Lime',	'Lime',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('D7F2C709-B8C6-44C8-8260-D8A0B7577C33',	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'HoleID',	'HoleID',	NULL,	7,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Midnight_Depth',	'Midnight Depth',	NULL,	5,	105,	0,	                    		'','TDC/Actual Depth 6AM'		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Report_Number',	'Report Number',	NULL,	5,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'NaCl',	'NaCl',	NULL,	5,	28,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'H24_Plan',	'H24 Plan',	NULL,	8,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'HGS_pc_or_ppb',	'HGS pc or ppb',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'MRAuto',	'MRAuto',	NULL,	7,	0,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Fluid_Loss_API',	'Fluid Loss API',	NULL,	5,	82,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'WP_CaCl2',	'WP CaCl2',	NULL,	5,	29,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'LastSurveyAzimuth',	'LastSurveyAzimuth',	NULL,	5,	165,	1,	                    		'',''		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'62B4A609-0CC4-4CD5-9770-384B55544EAA',	0,	'Hot_Mud_Weight',	'Hot Mud Weight',	NULL,	5,	48,	1,	                    		'',''		,	getdate(),	getdate())

end


insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'D7F2C709-B8C6-44C8-8260-D8A0B7577C33',	NULL)	

--Well Planning Cost - Actual Cost
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = '35F89DBC-6AAD-484F-B235-4489F94E887D')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'Activity',	'Activity',	NULL,	1,	0,	0,	'',                    	'TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'Comment',	'Comment',	NULL,	1,	0,	0, '',	                    	'TDC/Actual Cost'	,	getdate(),	getdate())
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'Cost',	'Cost',	NULL,	5,	0,	0,	    '',                	'TDC/Actual Cost',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'Duration',	'Duration',	NULL,	5,	0,	0,	'',                    	'TDC/Actual Cost',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'FromDate',	'FromDate',	NULL,	4,	0,	0,	                    		'','TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A4DB235F-6C65-4A24-9187-B4B4A8A58B3E',	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'HoleId',	'HoleId',	NULL,	7,	0,	1,	                    	''	,''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'IsActual',	'IsActual',	NULL,	6,	0,	0,	'',                    	'TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'IsHidden',	'IsHidden',	NULL,	6,	0,	0,	                    '',	'TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'MRAuto',	'MRAuto',	NULL,	7,	0,	1,	                    		'',''	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'Seq',	'Seq',	NULL,	2,	0,	0,	'',                    	'TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'ToDate',	'ToDate',	NULL,	4,	0,	0,	                    		'','TDC/Actual Cost'	,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'35F89DBC-6AAD-484F-B235-4489F94E887D',	0,	'WPCAuto',	'WPCAuto',	NULL,	7,	0,	1,	                    		'',''	,	getdate(),	getdate())
end

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'A4DB235F-6C65-4A24-9187-B4B4A8A58B3E',	NULL)	


--Well Planning - Actual Depth
if not exists (select TABLE_ID from FIELD_NAMES  where TABLE_ID = 'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'Comment',	'Comment',	NULL,	8,	0,	0,	                    	'','TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'Depth',	'Depth',	NULL,	5,	105,	0,	                    	'','TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'Duration',	'Duration',	NULL,	5,	0,	0,	                    	'','TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'FromDate',	'FromDate',	NULL,	4,	0,	0,	                    		'','TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5813A012-CFA8-45AB-93A1-E5A3C09CAE1D',	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'HoleId',	'HoleId',	NULL,	7,	0,	1,	                    		'','',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'IsActual',	'IsActual',	NULL,	6,	0,	0,	'',                    	'TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'IsHidden',	'IsHidden',	NULL,	6,	0,	0,'',	                    	'TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'Seq',	'Seq',	NULL,	2,	0,	0,	'',                    	'TDC/Actual Depth',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'ToDate',	'ToDate',	NULL,	4,	0,	0, '',	'TDC/Actual Depth'                    		,	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A7A595FC-DABD-4700-8AA6-5F4AA2AF6A6A',	0,	'WPLAuto',	'WPLAuto',	NULL,	7,	0,	1, '', ''	                    		,	getdate(),	getdate())
end

insert into Table_Links
(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
values
(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'5813A012-CFA8-45AB-93A1-E5A3C09CAE1D' ,	NULL)	


insert into tbl_Unit_Conversions
(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
values
('Well_Planning',	'Depth',	698,	698,	709,	709,	698,	105,	0)


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

