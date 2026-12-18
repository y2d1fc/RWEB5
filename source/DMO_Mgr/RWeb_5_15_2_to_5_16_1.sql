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
declare	@newDBVer_Minor int set @newDBVer_Minor = 16
declare	@newDBVer_Build int set @newDBVer_Build = 1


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
		and DBVer_Minor = 15 
		and ( DBVer_Build = 2)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

-- V5.16.0
--Platforms
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Platforms' and C.name = 'Project_ID')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Platforms', 'Project_ID', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Platforms ADD Project_ID uniqueidentifier NULL

		ALTER TABLE [dbo].[Platforms]  WITH CHECK ADD  CONSTRAINT [FK_Platforms_Well_Projects] FOREIGN KEY([Project_ID])
		REFERENCES [dbo].[Well_Projects] ([Project_ID])

		ALTER TABLE [dbo].[Platforms] CHECK CONSTRAINT [FK_Platforms_Well_Projects]
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--Well_Projects, Cuttings_Description_Header_Table, Well_Formation_Tops_Table
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Projects' and C.name = 'UTMZone')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Projects', 'UTMZone', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Projects', 'GridName', 'nvarchar(50) null', 'all', null, 0, 0

		exec sp_repldropcolumn 'Cuttings_Description_Header_Table', 'Calcimetry_Ca', 0, null, 0, 0
		exec sp_repladdcolumn  'Cuttings_Description_Header_Table', 'Calcimetry_Ca', 'float null', 'all', null, 0, 0
		
		exec sp_repldropcolumn 'Cuttings_Description_Header_Table', 'Calcimetry_mg', 0, null, 0, 0
		exec sp_repladdcolumn 'Cuttings_Description_Header_Table', 'Calcimetry_mg', 'float null', 'all', null, 0, 0
		
		exec sp_repldropcolumn 'Well_Formation_Tops_Table', 'Picks_Based_On', 0, null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Picks_Based_On', 'nvarchar(250) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Well_Projects ADD UTMZone bit NULL
		ALTER TABLE Well_Projects ADD GridName nvarchar(50)  NULL

		ALTER TABLE Cuttings_Description_Header_Table ALTER COLUMN Calcimetry_Ca float NULL 
		ALTER TABLE Cuttings_Description_Header_Table ALTER COLUMN Calcimetry_mg float NULL 
		ALTER TABLE Well_Formation_Tops_Table ALTER COLUMN Picks_Based_On nvarchar(250) NULL 
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--Well_Casing_Table
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Casing_Table' and C.name = 'Casing_Comments')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Casing_Table', 'Casing_Comments', 'nvarchar(100) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Casing_Table', 'Hole_Comments', 'nvarchar(100) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Well_Casing_Table ADD Casing_Comments nvarchar(100) null;
		ALTER TABLE Well_Casing_Table ADD Hole_Comments nvarchar(100) null;
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--Well_Planning
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Planning' and C.name = 'Seq')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Planning', 'Seq', 'int null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE well_planning ADD Seq int null
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--WLPView_Plot
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'WLPView_Plot' and C.name = 'ZAxisID')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'WLPView_Plot', 'ZAxisID', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_Plot', 'Y2AxisID', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE WLPView_Plot ADD ZAxisID uniqueidentifier null
		ALTER TABLE WLPView_Plot ADD Y2AxisID uniqueidentifier null
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

--LWD_TOOLS
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'LWD_TOOLS' and C.name = 'Max_ROP')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'LWD_TOOLS', 'Max_ROP', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE LWD_TOOLS ADD Max_ROP float null;
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end

	--Insert LWD_Tools
	Insert into tbl_Unit_Conversions 
	(tablename, fieldname, internalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id,Unit_Cat_Id, HasNoUnits)
	values 	('LWD_Tools', 'Max_ROP', 1183, 1184, 1186, 1186, 1184, 198, 0)

end

--LWD_OPS
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'LWD_OPS' and C.name = 'Drill')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'LWD_OPS', 'Drill', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_OPS', 'Wipe', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_OPS', 'Trip', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_OPS', 'Pump', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_OPS', 'Down', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_OPS', 'Lost', 'bit null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE LWD_OPS
			ADD [Drill] [bit] NULL,
			[Wipe] [bit] NULL,
			[Trip] [bit] NULL,
			[Pump] [bit] NULL,
			[Down] [bit] NULL,
			[Lost] [bit] NULL
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end

	
end


	

	--WELL-PLANNING-COST TABLE--
	if not exists (select name from sysobjects where name = 'Well_Planning_Cost')
	begin
		CREATE TABLE [dbo].[Well_Planning_Cost](
			[WPCAuto] [uniqueidentifier] NOT NULL,
			[HoleId] [uniqueidentifier] NOT NULL,
			[MRAuto] [uniqueidentifier] NULL,
			[IsActual] [bit] NOT NULL,
			[FromDate] [datetime] NULL,
			[ToDate] [datetime] NULL,
			[Seq] [int] NULL,
			[Activity] [nvarchar](50) NULL,
			[Duration] [float] NULL,
			[Cost] [float] NULL,
			[Comment] [nvarchar](150) NULL,
			[IsHidden] [bit] NOT NULL,
		 CONSTRAINT [PK_Well_Planning_Cost] PRIMARY KEY CLUSTERED 
		(
			[WPCAuto] ASC
		) ON [PRIMARY]
		) ON [PRIMARY]

		ALTER TABLE [dbo].[Well_Planning_Cost]  WITH CHECK ADD  CONSTRAINT [FK_Well_Planning_Cost_Morning_Report_Table] FOREIGN KEY([MRAuto])
		REFERENCES [dbo].[Morning_Report_Table] ([MRAuto])

		ALTER TABLE [dbo].[Well_Planning_Cost] CHECK CONSTRAINT [FK_Well_Planning_Cost_Morning_Report_Table]


		ALTER TABLE [dbo].[Well_Planning_Cost]  WITH CHECK ADD  CONSTRAINT [FK_Well_Planning_Cost_tblSideTrack] FOREIGN KEY([HoleId])
		REFERENCES [dbo].[tblSideTrack] ([HoleID])

		ALTER TABLE [dbo].[Well_Planning_Cost] CHECK CONSTRAINT [FK_Well_Planning_Cost_tblSideTrack]


-----disini kayaknya----
		--well_planning
		if @isPublisher = 1
		begin
			exec sp_repldropcolumn 'well_planning', 'fromdate', 0, null, 0, 0
			exec sp_repladdcolumn  'well_planning', 'fromdate', 'datetime null', 'all', null, 0, 0
		
			exec sp_repldropcolumn 'well_planning', 'todate', 0, null, 0, 0
			exec sp_repladdcolumn 'well_planning', 'todate', 'datetime null', 'all', null, 0, 0
		end
		else
		begin
			ALTER TABLE well_planning ALTER COLUMN fromdate datetime null
			ALTER TABLE well_planning ALTER COLUMN todate datetime null
		end

		if @@error <> 0
		begin
			rollback tran
			return
		end

		
	end
	


---------- FOR REX TEMPLATE ------

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'BitRunData';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME in ('''Comments''','DepthOut-BitRunData.DepthIn','DateOut-BitRunData.DateIn','FORMULA_1','FORMULA_2','FORMULA_3','FORMULA_4','FORMULA_5','FORMULA_6','FORMULA_7','FORMULA_8','FORMULA_19') ;


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'DepthOut-BitRunData.DepthIn'
           ,'Distance'              ,'Distance'
           ,5                       ,105
           ,0                       ,''
           ,'Bit Data/Depths'       ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_1'
           ,'Inner'                 ,'Inner'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_2'
           ,'Outer'                 ,'Outer'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_3'
           ,'Dull Char'             ,'Dull Char'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_4'
           ,'Location'              ,'Location'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_5'
           ,'Bearings'              ,'Bearings'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_6'
           ,'Gauge'                 ,'Gauge'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_7'
           ,'Other Char'            ,'Other Char'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_8'
           ,'Reason Pulled'         ,'Reason Pulled'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_19'
           ,'Hours'                 ,'Hours'
           ,1                       ,0
           ,0                       ,''
           ,'Bit Data/Details'      ,GETDATE()
           ,GETDATE()               )

GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'Dir_Survey_Hdr';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME='''Comments''';

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Directional Data/Details'      ,GETDATE()
           ,GETDATE()               )
GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'SWC_Shot_Table';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME in ('''Comments''','FORMULA_10','FORMULA_9','''Lithology''');

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Side Wall Cores/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_10'
           ,'Display Core Recovered'                 ,'Display Core Recovered'
           ,1                       ,0
           ,0                       ,''
           ,'Side Wall Cores/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_9'
           ,'Lithology'             ,'Lithology'
           ,1                       ,0
           ,0                       ,''
           ,'Side Wall Cores/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Lithology'''
           ,'Display Type'          ,'Display Type'
           ,1                       ,0
           ,0                       ,''
           ,'Side Wall Cores/Details'      ,GETDATE()
           ,GETDATE()               )
GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'tblMcores';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME in ('''Comments''','FORMULA_17','FORMULA_18','''Lithology''');

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Rotary Core Data/Details'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_17'
           ,'Lithology'             ,'Lithology'
           ,1                       ,0
           ,0                       ,''
           ,'Rotary Core Data/Details'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_18'
           ,'Display Core Recovered'             ,'Display Core Recovered'
           ,1                       ,0
           ,0                       ,''
           ,'Rotary Core Data/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Lithology'''
           ,'Display Type'          ,'Display Type'
           ,1                       ,0
           ,0                       ,''
           ,'Rotary Core Data/Details'      ,GETDATE()
           ,GETDATE()               )
GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'Well_Abandonment_Plug_Table';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME in ('''''','''Comments''');

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,''''''
           ,'Type'                  ,'Type'
           ,1                       ,0
           ,0                       ,''
           ,'Well Data/Plug Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Well Data/Plug Data'      ,GETDATE()
           ,GETDATE()               )
GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'Well_Casing_Table';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME='''Comments''';

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Casing Data/Details'      ,GETDATE()
           ,GETDATE()               )
GO

DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'Wireline_Pressure_Data_Table';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID AND FIELD_NAME in ('''Comments''','''MDT''');

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Wireline Pressures/Details'      ,GETDATE()
           ,GETDATE()               )


INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''MDT'''
           ,'Test'                  ,'Test'
           ,1                       ,0
           ,0                       ,''
           ,'Wireline Pressures/Details'      ,GETDATE()
           ,GETDATE()               )
GO

DELETE FROM tbl_Unit_Conversions
WHERE  TableName = 'Morning_Report_Table'
AND    FieldName in ('FORMULA_11','FORMULA_12','FORMULA_13','FORMULA_14','FORMULA_15','FORMULA_16');


INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_11'
           ,1183
           ,1184
           ,1186
           ,1186
           ,1184
           ,198
           ,0)

INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_12'
           ,565
           ,568
           ,1651
           ,1651
           ,1651
           ,85
           ,0)

INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_13'
           ,1024
           ,1028
           ,1026
           ,1026
           ,1026
           ,169
           ,0)

INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_14'
           ,1142
           ,1145
           ,1145
           ,1145
           ,1145
           ,191
           ,0)

INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_15'
           ,1424
           ,1430
           ,1427
           ,1427
           ,1427
           ,234
           ,0)

INSERT INTO [dbo].[tbl_Unit_Conversions]
           ([TableName]
           ,[FieldName]
           ,[InternalUnits_Id]
           ,[MetricUnits_Id]
           ,[ImperialUnits_Id]
           ,[API_Units_Id]
           ,[CustomUnits_Id]
           ,[Unit_Cat_Id]
           ,[HasNoUnits])
     VALUES
           ('Morning_Report_Table'
           ,'FORMULA_16'
           ,542
           ,545
           ,552
           ,552
           ,552
           ,82
           ,0)

GO


DECLARE @TABLE_ID uniqueidentifier;
SELECT @TABLE_ID = TABLE_ID
    FROM [TABLE_NAMES] 
    WHERE RWEB_ALIAS = 'Morning_Report_Table';

DELETE FROM FIELD_NAMES
WHERE TABLE_ID = @TABLE_ID 
AND FIELD_NAME in ('''Comments''','FORMULA_11','FORMULA_12','FORMULA_13','FORMULA_14','FORMULA_15','FORMULA_16');

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'''Comments'''
           ,'Layer'                 ,'Layer'
           ,1                       ,0
           ,0                       ,''
           ,'Morning Reports/Details'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_11'
           ,'ROP'                   ,'ROP'
           ,5                       ,198
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_12'
           ,'WOB'                   ,'WOB'
           ,5                       ,85
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_13'
           ,'SPP'                   ,'SPP'
           ,5                       ,169
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_14'
           ,'SRPM'                  ,'SRPM'
           ,5                       ,191
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_15'
           ,'STOR'                  ,'STOR'
           ,5                       ,234
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

INSERT INTO [dbo].[FIELD_NAMES]
           ([FIELD_ID]              ,[TABLE_ID]
           ,[SEQUENCE]              ,[FIELD_NAME]
           ,[RWEB_ALIAS]            ,[USER_ALIAS]
           ,[DATA_TYPE]             ,[UNIT_GROUP]
           ,[NO_QUERY]              ,[DEFAULT_FORMAT]
           ,[FIELD_GROUP]           ,[DATE_CREATED]
           ,[DATE_MODIFIED]         )
     VALUES
           (NEWID()                 ,@TABLE_ID
           ,0                       ,'FORMULA_16'
           ,'Flow Rate'             ,'Flow Rate'
           ,5                       ,105
           ,0                       ,''
           ,'Morning Reports/Mud Data'      ,GETDATE()
           ,GETDATE()               )

UPDATE FIELD_NAMES set NO_QUERY=0, FIELD_GROUP='Morning Reports'
WHERE FIELD_NAME='Report_Date' and TABLE_ID=@TABLE_ID


GO

----- END OF REX TEMPLATES ---


--end



-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO




