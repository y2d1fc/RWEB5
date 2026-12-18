
IF EXISTS (SELECT TOP 1 FIELD_NAME FROM FIELD_NAMES WHERE FIELD_NAME LIKE '%formula%')
BEGIN
	DELETE FROM FIELD_NAMES WHERE FIELD_NAME LIKE '%formula%' 
	DELETE FROM FIELD_NAMES WHERE FIELD_NAME LIKE '%''%' 
	DELETE FROM FIELD_NAMES WHERE FIELD_NAME LIKE 'DepthOut-BitRunData.DepthIn' 
END


----REX UPDATE-----------------------------------------------------------------------------------------------------------------
--Add Top Depth TVDRT and Bottom Depth TVDRT
insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Top_Depth_TVDRT',	'Top Depth TVDRT',	NULL,	5,	105,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())

insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Bottom_Depth_TVDRT',	'Bottom Depth TVDRT',	NULL,	5,	105,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())
--Add Top Depth TVDRT and Bottom Depth TVDRT

insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'06BC0AEC-3557-4392-A490-F0A3FB68E299', 0, 	'Date_off_Location',	'Date Off Location',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Well Data/Dates',	getdate(),	getdate())

insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'06BC0AEC-3557-4392-A490-F0A3FB68E299', 0, 	'PreDrilling_Cost',	'PreDrilling Cost',	NULL,	3,	0,	0,	   '###,##0.###0',                 	'Well Data/Financial',	getdate(),	getdate())

insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'06BC0AEC-3557-4392-A490-F0A3FB68E299', 0, 	'PostDrilling_Cost',	'PostDrilling Cost',	NULL,	3,	0,	0,	   '###,##0.###0',                 	'Well Data/Financial',	getdate(),	getdate())
	
insert into Field_names
(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
values 
(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B', 0, 	'Daily_Total_Cost',	'DGR Total Cost',	NULL,	3,	0,	0,	   '',                 	'Morning Reports/Details',	getdate(),	getdate())

----REX UPDATE-----------------------------------------------------------------------------------------------------------------


----REX UPDATE-----------------------------------------------------------------------------------------------------------------
if not exists (select QRY_TEMPLATEID from QUERY_TEMPLATES where QRY_TEMPLATEID = '0A37A366-ACD8-45F7-B645-B93E8EB813ED')
begin
	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('0A37A366-ACD8-45F7-B645-B93E8EB813ED',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'Batch Drilling',	'Well Data',	'CSV (Comma delimited)',	'Batch Drilling Data',	1,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Drilling_Phase</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Drilling_Rig</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well_Drilling_Rig</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well_Drilling_Rig</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well_Drilling_Rig</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/></ROOT>',	'QueryTemplate',	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate(),	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate())
end 

if not exists (select TABLE_ID from Table_names where TABLE_ID = 'A27B72AF-A1F9-416B-982B-6FA9605E9840')
begin
	--Drilling Phase
	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('A27B72AF-A1F9-416B-982B-6FA9605E9840',	'Drilling_Phase',	'Drilling_Phase',	NULL,	'',	'',	getdate(), getdate() )
	--Drilling Phase
	
	--Drilling Phase
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'Phase',	'Phase',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Phase',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'Well_Section',	'Well Section',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Phase',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'Start_Section_Date',	'Start Section Date',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Phase',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'End_Section_Date',	'End Section Date',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Phase',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'Comments',	'Comments',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Phase',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('68F29623-FDC9-40E2-B8E2-60256640C1E8',	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'DPAuto',	'DPAuto',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('71A3A262-0CB5-4FF1-8164-13405F786DCB',	'A27B72AF-A1F9-416B-982B-6FA9605E9840', 0, 	'HoleId',	'HoleId',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())
	--Drilling Phase
	
	--Drilling Phase
	--HoleId
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'71A3A262-0CB5-4FF1-8164-13405F786DCB' ,	NULL)
	--Drilling Phase
	
	--Drilling Rig
	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('BACEF03B-012A-4047-8836-1501E10F2DBE',	'Drilling_Rig',	'Drilling_Rig',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('D701C9AD-DF46-40B8-AFFE-F9F33370BC52',	'LU_ContractorTypeLink',	'LU_ContractorTypeLink_From_Well_Drilling_Rig',	NULL,	'ContractorTypeLinkID',	'',	getdate(), getdate() )
	
	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('442369CC-7063-4105-8352-7AA285343D67',	'LU_MasterContractors',	'LU_MasterContractors_From_Well_Drilling_Rig',	NULL,	'ContractorID',	'Contractor Name',	getdate(), getdate() )
	
	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('49DD1C23-9697-4D47-9173-9FEC5D89D291',	'LU_ContractorTypes',	'LU_ContractorTypes_From_Well_Drilling_Rig',	NULL,	'ContractorTypeID',	'ContractorType',	getdate(), getdate() )
	--Drilling Rig
	
	--Drilling Rig
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Phase',	'Phase',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Rig_Name',	'Rig Name',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Rig_RT_Above_Datum',	'Rig RT Above Datum',	NULL,	5,	105,	0,	   '###,##0.###0',                  	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Rig_KB_Above_Datum',	'Rig KB Above Datum',	NULL,	5,	105,	0,	   '###,##0.###0',                  	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Date_Time_On_Contract',	'Date Time On Contract',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Date_Time_Off_Contract',	'Date Time Off Contract',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Date_Time_On_Location',	'Date Time On Location',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Date_Time_Off_Location',	'Date Time Off Location',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'Date_Time_Rig_Released',	'Date Time Rig Released',	NULL,	4,	0,	0,	   'dd MMM yyyy',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'DRAuto',	'DRAuto',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('308E3EDA-90B8-4614-BB9C-461A86213877',	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'ContractorTypeLinkID',	'ContractorTypeLinkID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('B45ABAFF-7D23-402D-8245-F9F31AE5A0F2',	'BACEF03B-012A-4047-8836-1501E10F2DBE', 0, 	'HoleId',	'HoleId',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())
	
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('0FD49CB7-DA9F-4D3B-95F9-7C58F02AB88E',	'D701C9AD-DF46-40B8-AFFE-F9F33370BC52', 0, 	'ContractorTypeLinkID',	'ContractorTypeLinkID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A49978DA-E5F5-4B36-871F-10E59913E61B',	'D701C9AD-DF46-40B8-AFFE-F9F33370BC52', 0, 	'ContractorID',	'ContractorID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('611EF299-4840-414C-8F55-9E2BB7E676C0',	'D701C9AD-DF46-40B8-AFFE-F9F33370BC52', 0, 	'ContractorTypeID',	'ContractorTypeID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A1FC5EAA-7708-49EA-9D4B-5F1C70B026D0',	'442369CC-7063-4105-8352-7AA285343D67', 0, 	'ContractorName',	'Contractor Name',	NULL,	1,	0,	0,	   '',                 	'Date and Cost/Drilling Rig',	getdate(),	getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('E04E7F76-1F74-4528-AA75-FADCF131EF42',	'442369CC-7063-4105-8352-7AA285343D67', 0, 	'ContractorID',	'ContractorID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())
	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8B48F4E9-4FB8-440A-9F78-0CDD3FEAC60F',	'49DD1C23-9697-4D47-9173-9FEC5D89D291', 0, 	'ContractorTypeID',	'ContractorTypeID',	NULL,	7,	0,	1,	   '',                 	'',	getdate(),	getdate())
	--Drilling Rig
	
	--Drilling Rig
	--Hole Id
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	(newid(),	1,	'5BB4937B-981E-4832-83B8-EBD470F1D7FC',	'B45ABAFF-7D23-402D-8245-F9F31AE5A0F2' ,	NULL)	
	
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	(newid(),	1,	'0FD49CB7-DA9F-4D3B-95F9-7C58F02AB88E',	'308E3EDA-90B8-4614-BB9C-461A86213877' ,	NULL)	
	
	
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	(newid(),	1,	'E04E7F76-1F74-4528-AA75-FADCF131EF42',	'A49978DA-E5F5-4B36-871F-10E59913E61B' ,	NULL)
	
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	(newid(),	1,	'8B48F4E9-4FB8-440A-9F78-0CDD3FEAC60F',	'611EF299-4840-414C-8F55-9E2BB7E676C0' ,	NULL)
	--Drilling Rig
	
end		
----REX UPDATE-----------------------------------------------------------------------------------------------------------------
