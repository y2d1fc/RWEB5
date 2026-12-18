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
declare	@newDBVer_Build int set @newDBVer_Build = 3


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
		and ( DBVer_Build = 2)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select QRY_TEMPLATEID from QUERY_TEMPLATES where QRY_TEMPLATEID = '203980DB-80D7-49A4-830E-6EF705AE9FA2')
begin
	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('203980DB-80D7-49A4-830E-6EF705AE9FA2',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'LWD Pressure Data',	'LWD Data',	'CSV (Comma delimited)',	'LWD Pressure Data by Well.',	1,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>LWD_Header</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Pressure_Data_Table_LWD</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_LWD</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>MUD_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>BitRunData_From_LWDHeader</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_HOLE_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_TIME_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_TELEMETRY</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_TELEMETRYTYPES</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Well_Formation_Tops_Table_From_LWD_Pressure</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Formations_From_LWD_Pressure</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>',	'QueryTemplate',	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate(),	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate())

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	'Wireline_Pressure_Data_Table',	'Wireline_Pressure_Data_Table_LWD',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('9B572BD4-9AE5-4B83-A36C-552D878A16D0',	'LU_Formations',	'LU_Formations_From_LWD_Pressure',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('E6F48D28-9669-4992-9B8E-C3B5C8375A21',	'Well_Formation_Tops_Table',	'Well_Formation_Tops_Table_From_LWD_Pressure',	NULL,	'',	'',	getdate(), getdate() )

	if @@error <> 0
	begin
		rollback tran
		return
	end
end


if not exists (select FIELD_ID from Field_names where FIELD_ID = 'A30A1272-3E37-4795-AF61-EF4698240433')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A30A1272-3E37-4795-AF61-EF4698240433',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'WPDAuto',	'WPDAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('27BDA2A5-C7F7-4B1F-A57E-786BD941BB5F',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'WRAuto',	'WRAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('52201160-5FED-4392-BA1F-81DA02C1E96D',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Mobility',	'Mobility',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('404A47B0-22A9-4144-9AFD-7498F1A2285C',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'WellDeviation',	'Well Deviation',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('05633D8D-4F35-459B-B64F-FB680D2C0DAA',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestRate1',	'Pretest Rate 1',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('AC2513E9-BB7A-4A1A-BE1E-3262C7D08115',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestVol1',	'Pretest Volume 1',	NULL,	5,	242,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('1C0AE231-64B1-4043-8CB2-4475F1372CE7',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestDuration1',	'Pretest Duration 1',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('517703FF-B319-4CFB-91B5-B76F7AD54E5F',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestRate2',	'Pretest Rate 2',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('395430FB-E041-40A5-8D43-018B38228469',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestVol2',	'Pretest Volume 2',	NULL,	5,	242,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('178F5467-1AF2-4900-BD48-5DD411955C0D',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PretestDuration2',	'Pretest Duration 2',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('38857846-58AB-4917-9013-1D83270E55A2',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'AnnualPressureBefore',	'Annular Pressure Before',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('9044845C-9FED-4E58-BF71-530C13A02B21',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'AnnualPressureAfter',	'Annular Pressure After',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('3A962640-93BE-4AF2-8309-9D8218422FB2',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'InitialDrawDownPressure',	'Initial DrawDown Pressure',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A6F77FF9-7E41-42FD-AAFC-A2DE9F33321C',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeatDrawDownPressure1',	'Repeat DrawDown Pressure 1',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('6C83601A-5E01-4AD4-91EF-2C13F11FC4BC',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeatDrawDownPressure2',	'Repeat DrawDown Pressure 2',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('AFE9DE18-26F7-4527-81B8-69FCF3F7DA96',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'TotalTestTime',	'Total Test Time',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('570B5310-B687-47E9-B504-872EE21E47A1',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'TimeSinceDrilled',	'Time Since Drilled',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('ADE9E2BB-DBF9-4FC4-A47F-453075F13327',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'MudWeight',	'Mud Weight',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('B8DADB26-9BBD-49BD-8425-D3F1EEEA5F64',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'FinalTemperature',	'Final Temperature',	NULL,	5,	225,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('68B7A0B6-6259-4C7A-BCD2-F25D3D060407',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'SixSecSlope',	'6 Sec Slope',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('51ACB55A-6780-443A-B118-F7046B8C1F42',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'ProbeOrientation',	'Probe Orientation',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('FD454D3C-F5EC-4788-ADF4-919EAEAFEDE2',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'CirculationRate',	'Circulation Rate',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('BD9125FE-177C-4498-937E-25CEAF7E7866',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'PumpStatus',	'Pump Status',	NULL,	1,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('FEF3FA01-E9AC-4B72-AD72-54CD66FB32F4',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'TestType',	'Test Type',	NULL,	1,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('50F8AD0B-4A20-4E93-B7CC-7A1670E92848',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'QualityBitBestTest',	'Quality Bit Best Test',	NULL,	1,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('CFD27D8E-B004-4AE9-87D8-C2AA66731B6B',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'NumberBestTest',	'Number Best Test',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('93A29C62-281E-4A6D-9FEC-384A3687A322',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'TestTypeRemark',	'Test Type Remark',	NULL,	1,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('781F7135-8BCF-4CC6-9B42-B8735E1D95FB',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'ResultRemark',	'Result Remark',	NULL,	1,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('3857431A-8611-4A0E-BAA6-BA28DBC60AAA',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'InitialFormationEMW',	'Initial Formation EMW',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('608F613B-8E0B-42BE-BB71-65029A66852D',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeatFormationEMW1',	'Repeat Formation EMW 1',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('D1A71945-BF6D-43F2-96BC-7C894E6C5F4D',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeatFormationEMW2',	'Repeat Formation EMW 2',	NULL,	5,	144,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('F9AB40F5-C1EB-49BA-8FFB-E9E6137EA651',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeateFormationPressure1',	'Repeat Formation Pressure1',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('31F2957B-A2A0-43FE-8970-112E909A39D0',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'RepeateFormationPressure2',	'Repeat Formation Pressure2',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5304E264-48D9-468C-8161-7B1D15D3F1B9',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Pretest_Number',	'Pretest Number',	NULL,	2,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('DAE4B21E-0CCF-4622-A73E-EA39035F8A12',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Set_Time',	'Set Time',	NULL,	4,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('624D8DF6-2514-4E35-8537-4A387018911C',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Pretest_Depth_MD',	'Pretest Depth MD',	NULL,	5,	105,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('3D94D264-65B5-4157-A20A-21A935CA6E05',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Pretest_Depth_TVDSS',	'Pretest Depth TVDSS',	NULL,	5,	105,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('E0C91B5B-21A6-4E0B-BEC0-7D48CFECFFB7',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'ISIP_psia',	'ISIP psia',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('74F20FF8-B8F3-4114-A7F9-DDC4038CB192',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'FSIP_psia',	'FSIP_psia',	NULL,	5,	169,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('9E575F24-3C43-48E7-9DE8-3AD8D25FCBBA',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'Comments',	'Comments',	NULL,	8,	0,	0,	'', 'LWD Pressures',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('01538E81-2FB4-4CFD-AE41-ED6556A95280',	'E5115E66-A7CD-4956-82AA-E73FE1D41B1C',	0,	'FTAuto',	'FTAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('1009476C-0F3B-440E-BD0B-CA62756E1417',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Actual_Prognosis_MD',	'Actual MD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('9A412FE9-9862-4A6B-B5A2-1708354F6C32',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Actual_Prognosis_TVD',	'Actual TVD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8E8BE944-87C0-4C7E-9DA8-8DCF4A5EC7EC',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'BasinID',	'BasinID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('4705E601-9D57-412B-A4C2-F181E5BF405E',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Comments',	'Comments',	NULL,	8,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('31E66402-D54F-49EA-B658-A2FA5C00173A',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Depth_Prognosis_MD',	'Depth Prognosis MD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5BBA711F-0EFA-4C1A-B9A0-D4CCE7B2BC84',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Depth_Prognosis_TVD',	'Depth Prognosis TVD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('EFF8BF48-6608-4BF1-8B84-6743D439A431',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'FmAge',	'Formation Age',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('C21BE3C2-9476-4CD6-A30C-2B6DC1183D7D',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'FormationID',	'FormationID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('CD5CEDBE-430E-4AEC-B0F3-93DC8A7C7DD8',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'FTAuto',	'FTAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('C55ECBFE-19CA-4E4A-B0FA-D00E39ABD2B1',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'HoleId',	'HoleId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('0D505D1E-427F-4578-94B4-86E4335A5D73',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Picks_Based_On',	'Picks Based On',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('C1FA99CD-E91B-409F-965B-AE5F32AF72FB',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'SeismicEvent',	'Seismic Event',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('0B9D251D-AA32-4357-84A7-1DD72DE5D28B',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'Seq',	'Seq',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('FEB718ED-B4CF-4DB8-91CA-78718A530BE2',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'ShowDepthLine',	'ShowDepthLine',	NULL,	5,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('CB4D1280-C43F-4238-8434-7664F4C4662E',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'ShowFormationLabel',	'ShowFormationLabel',	NULL,	5,	0,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('3E7312D2-974A-4E9F-8F5A-B4B01548C4CB',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'ThicknessMD',	'Thickness MD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('E49A14C4-45CF-4EE1-A776-754FCD16C0BF',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'ThicknessTVT',	'Thickness TVD',	NULL,	5,	105,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('493F3B1A-83D7-4924-8CFD-1212604145BF',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'TWT',	'TWT',	NULL,	5,	231,	0,	'', 'LWD Pressures/Formation',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('CD32EB19-D8F3-468C-B7D2-D65D5B01B6DC',	'E6F48D28-9669-4992-9B8E-C3B5C8375A21',	0,	'UserSetID',	'UserSetID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('F5AEBD7A-D923-48B4-A916-E8E57E8D235F',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Age_max',	'Age max',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('D068C055-031B-4124-8205-E5F2C555AF83',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Age_min',	'Age min',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('D3A12F5E-0861-4553-948F-8F029157BAE1',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'AGSO_Id',	'AGSO_Id',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5C2A3BCF-061B-4CF6-8631-9251959CD60C',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'BasinID',	'BasinID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('327F724E-503F-4290-8F3C-BBA4558A08EA',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Comments',	'Comments',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('74C57A89-3703-49EC-A23D-31D0EEFBD356',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Currency',	'Currency',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('C8A0E00E-344A-4F87-AFA2-0F8153CFFA02',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'DataSourceID',	'DataSourceID',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('9A05B4D5-40B5-4E68-9FA0-B2E345F19EFE',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Formation_Name',	'Formation Name',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8719A73E-8B60-4F9C-A166-0BA28FA95900',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'FormationID',	'FormationID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('3A0DB10B-5467-429E-91D2-4890E1AB805B',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Old_name',	'Old name',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('27A4C543-C126-43EB-9183-1046BAC4A339',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Overlying_unit',	'Overlying unit',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('FCF3673B-5A6A-413C-BEC8-99816A11321E',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Parent_unit',	'Parent unit',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('6C3DA255-6DEC-410E-A30C-38ED7934CE7F',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Preferred_name',	'Preferred name',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('480AE534-0A6F-48A4-AE38-E78642E47714',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Status',	'Status',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8A3484D4-75AB-44DC-BC25-D8873BBD7D65',	'9B572BD4-9AE5-4B83-A36C-552D878A16D0',	0,	'Underlying_unit',	'Underlying unit',	NULL,	1,	0,	0,	'', 'LWD Pressures/Formation/Pick',  getdate(), getdate())

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select LINK_ID from Table_Links where LINK_ID = 'A9553FC2-41D0-4EE3-A294-3D558E25A875')
begin
	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('A9553FC2-41D0-4EE3-A294-3D558E25A875',	1,	'3E97FFBF-30AD-4984-A1FC-19AC5F4B16BF',	'27BDA2A5-C7F7-4B1F-A57E-786BD941BB5F',	NULL)	

	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('3069DA28-446E-46EA-A794-B061154EF981',	1,	'CD5CEDBE-430E-4AEC-B0F3-93DC8A7C7DD8',	'01538E81-2FB4-4CFD-AE41-ED6556A95280',	NULL)

	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('0219D2FA-D95B-4F08-99A8-8F5236571A71',	1,	'8719A73E-8B60-4F9C-A166-0BA28FA95900',	'C21BE3C2-9476-4CD6-A30C-2B6DC1183D7D',	NULL)	

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--Add Unit Baru cu in/s and c3/s
if not exists (select ref_customary_unit_of_measure from Posc_Conv where ref_customary_unit_of_measure = 'cm3/s')
begin
	insert into Posc_Conv
	(ref_customary_unit_of_measure, ref_si_unit_of_measure, factor_a, factor_b, factor_c, factor_d, Unit_Id)
	values
	('cm3/s', 'm/s', 0, 0.000001, 1, 0, 807)
end
	
if not exists (select ref_customary_unit_of_measure from Posc_Conv where ref_customary_unit_of_measure = 'cu in/s')
begin
	insert into Posc_Conv
	(ref_customary_unit_of_measure, ref_si_unit_of_measure, factor_a, factor_b, factor_c, factor_d, Unit_Id)
	values
	('cu in/s', 'm/s', 0, 0.00001638698846677003, 1, 0, 808)
end 

if not exists (select LU_Id from lu_units where LU_Id = 1664)
begin
	insert into lu_units 
	(LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag)
	values
	(1664, 807, 82, 'cm3/s', 'cubic centimetres/second', 0)
end 

if not exists (select LU_Id from lu_units where LU_Id = 1665)
begin
	insert into lu_units 
	(LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag)
	values
	(1665, 808, 82, 'cu in/s', 'cubic inch/second', 0)
end
	--Add Unit Baru cu in/s and c3/s





-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================
GO




