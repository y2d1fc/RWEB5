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
declare	@newDBVer_Build int set @newDBVer_Build = 9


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
		and ( DBVer_Build = 8)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


-------------------------------------------------------------------------------------------------------
--Add YFC 20250925
----------Add Field Gas Table (He, H2, Argon, O2, N2---------------------------------------------------
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'tblMLGasData' and C.name = 'He')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'tblMLGasData', 'He', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'H2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'Argon', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'N2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'O2', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE tblMLGasData
		ADD He FLOAT NULL, 
			H2 FLOAT NULL, 
			Argon FLOAT NULL, 
			N2 FLOAT NULL, 
			O2 FLOAT NULL
	end
	if @@error <> 0
	begin
		rollback tran
		return
	end

	if not exists (select TableName from tbl_Unit_Conversions where TableName = 'tblMLGasData' and FieldName = 'He')
	begin
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'tblMLGasData',	'He',	1636,	1636,	1636,	1636,	1636,	249,	0	

		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'tblMLGasData',	'H2',	1636,	1636,	1636,	1636,	1636,	249,	0	

		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'tblMLGasData',	'Argon',	1636,	1636,	1636,	1636,	1636,	249,	0	
	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'tblMLGasData',	'N2',	1636,	1636,	1636,	1636,	1636,	249,	0	

		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'tblMLGasData',	'O2',	1636,	1636,	1636,	1636,	1636,	249,	0
	end
end 

	
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Gas_Table' and C.name = 'MinHe')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Gas_Table', 'MinHe', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxHe', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinH2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxH2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinArgon', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxArgon', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinN2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxN2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'He', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'H2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'Argon', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'N2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'O2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'O2_N2', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Gas_Table
		ADD MinHe FLOAT NULL,
			MaxHe FLOAT NULL,
			MinH2 FLOAT NULL, 
			MaxH2 FLOAT NULL, 
			MinArgon FLOAT NULL, 
			MaxArgon FLOAT NULL, 
			MinN2 FLOAT NULL, 
			MaxN2 FLOAT NULL, 
			MinO2 FLOAT NULL,	
			MaxO2 FLOAT NULL,
			He FLOAT NULL,
			H2 FLOAT NULL, 
			Argon FLOAT NULL, 
			N2 FLOAT NULL, 
			O2 FLOAT NULL,
			O2_N2 FLOAT NULL	
	end
	if @@error <> 0
	begin
		rollback tran
		return
	end

	if not exists (select TableName from tbl_Unit_Conversions where TableName = 'Gas_Table' and FieldName = 'MinHe')
	begin
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MinHe',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MaxHe',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MinH2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MaxH2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MinArgon',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MaxArgon',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MinN2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MaxN2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MinO2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'MaxO2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'He',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'H2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'Argon',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'N2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'O2',	1636,	1636,	1636,	1636,	1636,	249,	0	
		insert into tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits)
		select 'Gas_Table',	'O2_N2',	1636,	1636,	1636,	1636,	1636,	249,	0
	end
end

----------End Add Field Gas Table (He, H2, Argon, O2, N2---------------------------------------------------


----------REX (He, H2, Argon, O2, N2---------------------------------------------------
if not exists (select TABLE_ID from Field_names where FIELD_NAME = 'He' and RWEB_ALIAS = 'Helium' and FIELD_GROUP = 'Mud Log Data/Gas Data')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'He',	'Helium',	NULL,	5,	249,	0,	'',                    	'Mud Log Data/Gas Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'H2',	'H2',	NULL,	5,	249,	0,	'',                    	'Mud Log Data/Gas Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'Argon',	'Argon',	NULL,	5,	249,	0,	'',                    	'Mud Log Data/Gas Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'O2',	'O2',	NULL,	5,	249,	0,	'',                    	'Mud Log Data/Gas Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'97AC43B1-A888-45DF-893F-6BD216F84F47',	0,	'N2',	'N2',	NULL,	5,	249,	0,	'',                    	'Mud Log Data/Gas Data',	getdate(), getdate())
end


if not exists (select TABLE_ID from Field_names where FIELD_NAME = 'He' and RWEB_ALIAS = 'Helium' and FIELD_GROUP = 'Morning Reports/Gas Data/Unit Data')
begin
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'He',	'Helium',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Unit Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'H2',	'H2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Unit Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'Argon',	'Argon',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Unit Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'O2',	'O2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Unit Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'N2',	'N2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Unit Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MaxHe',	'Max Helium',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Max Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MaxH2',	'Max H2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Max Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MaxArgon',	'Max Argon',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Max Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MaxO2',	'Max O2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Max Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MaxN2',	'Max N2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Max Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MinHe',	'Min Helium',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Min Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MinH2',	'Min H2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Min Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MinArgon',	'Min Argon',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Min Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MinO2',	'Min O2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Min Data',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'MinN2',	'Min N2',	NULL,	5,	249,	0,	'',                    	'Morning Reports/Gas Data/Min Data',	getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'0831DA95-4DC0-4EE2-AE86-81C545545977',	0,	'O2_N2',	'O2/N2',	NULL,	5,	0,	0,	'',                    	'Morning Reports/Gas Data/Ratios',	getdate(), getdate())
end


----------REX (He, H2, Argon, O2, N2---------------------------------------------------


--YFC20250930 Update field Inner_Barrel_Type menjadi nvarchar(100), Update field PumpStatus dari float menjadi nvarchar(10)
if @isPublisher = 1
begin
	--Please change the name of your Publication
	--To check DB Publisher Property
	--EXEC sp_helpmergepublication @publication = 'YourMergePublicationName';

	--Please change the name of your Publication
	EXEC sp_changemergepublication
		@publication = 'YourMergePublicationName', 
		@property = 'publication_compatibility_level',
		@value = '90RTM',
		@force_invalidate_snapshot = 1,
		@force_reinit_subscription = 1;


	--Please change the name of your Publication
	EXEC sp_changemergepublication
		@publication = 'YourMergePublicationName',
		@property = 'replicate_ddl',
		@value = 1;

 	ALTER TABLE Core_Header_Table
	ALTER COLUMN Inner_Barrel_Type NVARCHAR(100) NULL

	ALTER TABLE Wireline_Pressure_Data_Table
	ALTER COLUMN PumpStatus NVARCHAR(10) NULL

	ALTER TABLE WLPView_PlotSeries
	ALTER COLUMN SeriesLabel VARCHAR(150) NULL
end
else
begin
	ALTER TABLE Core_Header_Table
	ALTER COLUMN Inner_Barrel_Type NVARCHAR(100) NULL

	ALTER TABLE Wireline_Pressure_Data_Table
	ALTER COLUMN PumpStatus NVARCHAR(10) NULL

	ALTER TABLE WLPView_PlotSeries
	ALTER COLUMN SeriesLabel VARCHAR(150) NULL
end


-- to avoid error in importing XML because the data is already set in RWEB default 5152
update LU_Formations
set Formation_Name = 'Blank'
where FormationID = 4933


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

