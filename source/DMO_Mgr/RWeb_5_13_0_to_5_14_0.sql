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
declare	@newDBVer_Minor int set @newDBVer_Minor = 14
declare	@newDBVer_Build int set @newDBVer_Build = 0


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
		and DBVer_Minor = 13 
		and ( DBVer_Build = 0 OR DBVer_Build = 1 OR DBVer_Build = 2 )
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 




-- add new fields on Well_Abandonment_Plug_Table (AS)
if exists (select name from sysobjects where name = 'Well_Abandonment_Plug_Table')
begin

	declare @tblId bigint
	select @tblId = id from sysobjects where name = 'Well_Abandonment_Plug_Table'

	if not exists(select name from syscolumns where id = @tblId and name = 'Plug_Name')
	begin
	
		if @isPublisher = 1
		begin
			exec sp_repladdcolumn 'Well_Abandonment_Plug_Table', 'Plug_Name', 'nvarchar(15) null', 'all', null, 0, 0
		end
		else
		begin
			Alter Table Well_Abandonment_Plug_Table add Plug_Name nvarchar(15) null
		end 
		
		if @@error <> 0
		begin
			rollback tran
			return
		end
	end
end


 --FOR ADD RECORD FOR REX

DECLARE @tblMLGasData UNIQUEIDENTIFIER
DECLARE @tblGasTable UNIQUEIDENTIFIER
DECLARE @fldCO2 UNIQUEIDENTIFIER
DECLARE @fldH2S UNIQUEIDENTIFIER
DECLARE @fldCO2_ UNIQUEIDENTIFIER
DECLARE @fldH2S_ UNIQUEIDENTIFIER
DECLARE @fldMinCO2 UNIQUEIDENTIFIER
DECLARE @fldMaxCO2 UNIQUEIDENTIFIER
DECLARE @fldMinH2S UNIQUEIDENTIFIER
DECLARE @fldMaxH2S UNIQUEIDENTIFIER


SELECT @tblMLGasData = '{97AC43B1-A888-45DF-893F-6BD216F84F47}'
SELECT @tblGasTable = '{0831DA95-4DC0-4EE2-AE86-81C545545977}'

SELECT @fldCO2 = '{B54CDDEE-3E36-4017-B0C6-EBE73B89CC4B}'
SELECT @fldH2S = '{8152BF09-4B13-4E97-BA4F-D2DC489ADD99}'
SELECT @fldCO2_ = '{45C8369F-4556-4256-96EB-464FA622FEBB}'
SELECT @fldH2S_ = '{E71D228D-A8D3-4B89-881A-96937F5644B7}'
SELECT @fldMinCO2 = '{5AEFE5B6-EE21-484B-A62C-C7A211555E82}'
SELECT @fldMaxCO2 = '{0473E76C-6DCE-423D-88BE-D835BD868A0B}'
SELECT @fldMinH2S = '{EC4E143D-7CBE-48BA-9E19-9ABC3B32FB8F}'
SELECT @fldMaxH2S = '{74721DEF-64B8-47E4-9DD2-BE1309B64E0E}'

 --FOR MUD LOG DATA
 IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldCO2)
	 INSERT INTO FIELD_NAMES 
	 (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	 SELECT @fldCO2, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'tblMLGasData'), 0, 'CO2', 'CO2', NULL, 5, 249, 0, '', 'Mud Log Data/Gas Data', GETDATE(), GETDATE()

 
 IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldH2S)
	 INSERT INTO FIELD_NAMES
	 (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	 SELECT @fldH2S, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'tblMLGasData'), 0, 'H2S', 'H2S', NULL, 5, 249, 0, '', 'Mud Log Data/Gas Data', GETDATE(), GETDATE()
 

 --FOR GAS TABLE
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldCO2_)	
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldCO2_, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'CO2', 'CO2', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Unit Data', GETDATE(), GETDATE()
  
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldMinCO2)
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldMinCO2, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'MinCO2', 'Min CO2', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Min Data', GETDATE(), GETDATE()
  
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldMaxCO2)
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldMaxCO2, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'MaxCO2', 'Max CO2', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Max Data', GETDATE(), GETDATE()
  
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldH2S_)
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldH2S_, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'H2S', 'H2S', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Unit Data', GETDATE(), GETDATE()
  
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldMinH2S)
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldMinH2S, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'MinH2S', 'Min H2S', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Min Data', GETDATE(), GETDATE()
  
  IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @fldMaxH2S)
	  INSERT INTO FIELD_NAMES 
	  (FIELD_ID, TABLE_ID, SEQUENCE, FIELD_NAME, RWEB_ALIAS, USER_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DEFAULT_FORMAT, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
	  SELECT @fldMaxH2S, (select TABLE_ID  from TABLE_NAMES WHERE TABLE_NAME  = 'Gas_Table'), 0, 'MaxH2S', 'Max H2S', NULL, 5, 249, 0, '', 'Morning Reports/Gas Data/Max Data', GETDATE(), GETDATE()
  

 --FOR MORNING REPORT
  UPDATE FIELD_NAMES SET RWEB_ALIAS = 'DGR Oil/Water CaCl2'
  WHERE FIELD_ID = 'E844D9F9-6C34-4388-AA17-C6F96FE711F2'




--FOR LITHOLOGY

if not exists (select name from sysobjects where name = 'Well_Planning')
begin

	-- Creating table 'Well_Planning'
	CREATE TABLE [dbo].[Well_Planning] (
		[WPLAuto] uniqueidentifier  NOT NULL,
		[HoleId] uniqueidentifier  NOT NULL,
		[IsActual] bit  NOT NULL,
		[FromDate] datetime  NOT NULL,
		[ToDate] datetime  NOT NULL,
		[Depth] float  NOT NULL,
		[Comment] nvarchar(255)  NULL,
		[Duration] float  NOT NULL,
		[IsHidden] bit  NOT NULL
	)


	-- Creating primary key on [WPLAuto] in table 'Well_Planning'
	ALTER TABLE [dbo].[Well_Planning]
	ADD CONSTRAINT [PK_Well_Planning]
		PRIMARY KEY CLUSTERED ([WPLAuto] ASC);



	-- Creating foreign key on [HoleId] in table 'Well_Planning'
	ALTER TABLE [dbo].[Well_Planning]
	ADD CONSTRAINT [FK_Well_Planning_tblSideTrack]
		FOREIGN KEY ([HoleId])
		REFERENCES [dbo].[tblSideTrack]
			([HoleID])
		ON DELETE NO ACTION ON UPDATE NO ACTION;


	-- Creating non-clustered index for FOREIGN KEY 'FK_Well_Planning_tblSideTrack'
	CREATE INDEX [IX_FK_Well_Planning_tblSideTrack]
	ON [dbo].[Well_Planning]
		([HoleId]);


	/* please add article manually

	if @isPublisher = 1
	begin

		DECLARE @publication AS sysname;
		DECLARE @table AS sysname;
		DECLARE @dbname as sysname;
		DECLARE @schemaowner AS sysname;

		SELECT @dbname = db_name()
		SET @publication = @dbname + '_Pub'; 
		SET @table = N'Well_Planning';

		exec sp_addarticle @publication, @table, @table, @table 
	end
	*/


end



--RWEB REPORTING - 2013-11-13
if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Well_Casing_Table' and FieldName = 'Casing_Depth')
Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
	ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
	('Well_Casing_Table', 'Casing_Depth', 698, 698, 709, 709, 698, 105, 0)


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO