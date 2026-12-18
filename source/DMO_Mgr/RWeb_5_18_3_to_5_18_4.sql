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
declare	@newDBVer_Build int set @newDBVer_Build = 4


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
		and ( DBVer_Build = 3)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'tblMLGasData' and C.name = 'C1In')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'tblMLGasData', 'TotalGasIn', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C1In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C2In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C3In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'iC4In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'nC4In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'iC5In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'nC5In', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'TotalGasNet', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C1Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C2Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'C3Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'iC4Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'nC4Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'iC5Net', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'nC5Net', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE tblMLGasData
		  ADD TotalGasIn float 
			, C1In float 
			, C2In float 
			, C3In float 
			, iC4In float 
			, nC4In float 
			, iC5In float 
			, nC5In float 
			, TotalGasNet float 
			, C1Net float 
			, C2Net float 
			, C3Net float 
			, iC4Net float 
			, nC4Net float 
			, iC5Net float 
			, nC5Net float 
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'TotalGasIn',	1635,	1635,	1637,	1637,	1637,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C1In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C2In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C3In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'iC4In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'nC4In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'iC5In',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'nC5In',	1636,	1636,	1636,	1636,	1636,	249,	0)


	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'TotalGasNet',	1635,	1635,	1637,	1637,	1637,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C1Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C2Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'C3Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'iC4Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'nC4Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'iC5Net',	1636,	1636,	1636,	1636,	1636,	249,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('tblMLGasData',	'nC5Net',	1636,	1636,	1636,	1636,	1636,	249,	0)




	--UPDATE REX
	--ADD C1In
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C1In',	'C1 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C2In',	'C2 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C3In',	'C3 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'iC4In',	'iC4 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'nC4In',	'nC4 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'iC5In',	'iC5 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'nC5In',	'nC5 In',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'TotalGasIn',	'Total Gas In',	NULL,	5,	249,	0,	'', 'Mud Log Data',  getdate(), getdate())

	--ADD C1Net
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C1Net',	'C1 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C2Net',	'C2 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'C3Net',	'C3 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'iC4Net',	'iC4 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'nC4Net',	'nC4 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'iC5Net',	'iC5 Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'nC5Net',	'nC5Net',	NULL,	5,	249,	0,	'', 'Mud Log Data/Gas Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'TotalGasNet',	'Total Gas Net',	NULL,	5,	249,	0,	'', 'Mud Log Data',  getdate(), getdate())

	--UPDATE C1Out
	update Field_names set RWEB_ALIAS = 'C1 Out' where FIELD_NAME = 'C1' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'C2 Out' where FIELD_NAME = 'C2' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'C3 Out' where FIELD_NAME = 'C3' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'iC4 Out' where FIELD_NAME = 'iC4' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'nC4 Out' where FIELD_NAME = 'nC4' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'iC5 Out' where FIELD_NAME = 'iC5' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'nC5 Out' where FIELD_NAME = 'nC5' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'
	update Field_names set RWEB_ALIAS = 'Total Gas Out' where FIELD_NAME = 'TotalGas' and TABLE_ID = '97AC43B1-A888-45DF-893F-6BD216F84F47'

end



-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================
GO




