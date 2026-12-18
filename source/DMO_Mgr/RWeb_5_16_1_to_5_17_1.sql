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
declare	@newDBVer_Minor int set @newDBVer_Minor = 17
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
		and DBVer_Minor = 16 
		and ( DBVer_Build = 1)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

-- V5.17.1
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Formation_Tops_Table' and C.name = 'Depth_Prognosis_TVDSS')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Depth_Prognosis_TVDSS', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Actual_Prognosis_TVDSS', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Depth_Bottom_Prognosis_MD', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Depth_Bottom_Prognosis_TVD', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Depth_Bottom_Prognosis_TVDSS', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Actual_Bottom_Prognosis_MD', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Actual_Bottom_Prognosis_TVD', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Formation_Tops_Table', 'Actual_Bottom_Prognosis_TVDSS', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE [dbo].[Well_Formation_Tops_Table]
		  ADD [Depth_Prognosis_TVDSS] [float] NULL,
			   [Actual_Prognosis_TVDSS] [float] NULL,
			   [Depth_Bottom_Prognosis_MD] [float] NULL,
			   [Depth_Bottom_Prognosis_TVD] [float] NULL,
			   [Depth_Bottom_Prognosis_TVDSS] [float] NULL,
			   [Actual_Bottom_Prognosis_MD] [float] NULL,
			   [Actual_Bottom_Prognosis_TVD] [float] NULL,
			   [Actual_Bottom_Prognosis_TVDSS] [float] NULL
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end

	--------AP3: PINDAHIN KE ATAS (SCRIPT ADD COLUMN DI WELL_FORMATION_TOPS_TABLE------------------------------------------------------------------------------
	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Actual_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Depth_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Depth_Bottom_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Depth_Bottom_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Depth_Bottom_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Actual_Bottom_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Actual_Bottom_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Well_Formation_Tops_Table',	'Actual_Bottom_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Table' and C.name = 'Platform_ID')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Table', 'Platform_ID', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'IsBatchDrilling', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'PreDrilling_Cost', 'money null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'PostDrilling_Cost', 'money null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'AFE_EndOfWell', 'DateTime null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'OtherComments', 'nvarchar(200) null', 'all', null, 0, 0

		exec sp_repladdcolumn 'tblSideTrack', 'BottomHole_TD', 'float null', 'all', null, 0, 0

	end
	else
	begin
		ALTER TABLE Well_Table
			ADD [Platform_ID] [uniqueidentifier] NULL,
				[IsBatchDrilling] [bit] NULL,
				[PreDrilling_Cost] [money] NULL,
				[PostDrilling_Cost] [money] NULL,
				[AFE_EndOfWell] [DateTime] NULL,
				[OtherComments] nvarchar(200) NULL

		ALTER TABLE tblSideTrack
			ADD 
				[BottomHole_TD] [float] NULL

	end

	if @@error <> 0
	begin
		rollback tran
		return
	end



--------AP1: ini ngga pakai statement if not exists (select name from sysobjects where name = 'xxxxxx')-----------------------
	--CREATE DRILLING PHASE TABLE--
	if not exists (select name from sysobjects where name = 'Drilling_Phase')
	begin
		CREATE TABLE [dbo].[Drilling_Phase]
		(
			[DPAuto] [uniqueidentifier] NOT NULL,
			[HoleId] [uniqueidentifier] NOT NULL,
			[Phase] [int] NULL,
			[Well_Section] [nvarchar](50) NULL,
			[Rig_KB_Above_Datum] [float] NULL,
			[Rig_RT_Above_Datum] [float] NULL,
			[Start_Section_Date] [datetime] NULL,
			[End_Section_Date] [datetime] NULL,
			[Comments] [ntext] NULL,
			[IsSpud] [bit] NULL,
			[IsTdReached] [bit] NULL,
			[IsStart] [bit]	NULL,
			[IsEnd] [bit] NULL,
			[IsExcludeRigWell] [bit] NULL
			CONSTRAINT [PK_Drilling_Phase] PRIMARY KEY CLUSTERED 
			(
				[DPAuto] ASC
			)
			WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
		)	ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
	end
	


--------AP2: ini ngga pakai statement if not exists (select name from sysobjects where name = 'xxxxxx')-----------------------
	--CREATE DRILLING RIG TABLE--
	if not exists (select name from sysobjects where name = 'Drilling_Rig')
	begin
		CREATE TABLE [dbo].[Drilling_Rig]
		(
			[DRAuto] [uniqueidentifier] NOT NULL,
			[HoleId] [uniqueidentifier] NOT NULL,
			[Phase] [nvarchar](50) NULL,
			[ContractorTypeLinkID] [uniqueidentifier] NULL,
			[Rig_Name] [nvarchar](50) NULL,
			[Rig_RT_Above_Datum] [float] NULL,
			[Rig_KB_Above_Datum] [float] NULL,
			[Date_Time_On_Contract] [datetime] NULL,
			[Date_Time_On_Location] [datetime] NULL,
			[Date_Time_Off_Location] [datetime] NULL,
			[Date_Time_Off_Contract] [datetime] NULL,
			[Date_Time_Rig_Released] [datetime] NULL,
			CONSTRAINT [PK_Drilling_Rig] PRIMARY KEY CLUSTERED 
			(
				[DRAuto] ASC
			)
			WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
		)	ON [PRIMARY]

		ALTER TABLE [dbo].[Drilling_Phase]  WITH CHECK ADD  CONSTRAINT [FK_Drilling_Phase_tblSideTrack] FOREIGN KEY([HoleId])
		REFERENCES [dbo].[tblSideTrack] ([HoleID])

		ALTER TABLE [dbo].[Drilling_Phase] CHECK CONSTRAINT [FK_Drilling_Phase_tblSideTrack]

		ALTER TABLE [dbo].[Drilling_Rig]  WITH CHECK ADD  CONSTRAINT [FK_Drilling_Rig_LU_ContractorTypeLink] FOREIGN KEY([ContractorTypeLinkID])
		REFERENCES [dbo].[LU_ContractorTypeLink] ([ContractorTypeLinkID])

		ALTER TABLE [dbo].[Drilling_Rig] CHECK CONSTRAINT [FK_Drilling_Rig_LU_ContractorTypeLink]

		ALTER TABLE [dbo].[Drilling_Rig]  WITH CHECK ADD  CONSTRAINT [FK_Drilling_Rig_tblSideTrack] FOREIGN KEY([HoleId])
		REFERENCES [dbo].[tblSideTrack] ([HoleID])

		ALTER TABLE [dbo].[Drilling_Rig] CHECK CONSTRAINT [FK_Drilling_Rig_tblSideTrack]
	end
	

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) 
	VALUES
	('tblSidetrack', 'BottomHole_TD', 698, 698, 709, 709, 698, 105, 0)

	INSERT INTO tbl_Unit_Conversions
	(TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) 
	VALUES
	('Drilling_Phase', 'Rig_KB_Above_Datum', 698, 698, 709, 709, 698, 105, 0)

	INSERT INTO tbl_Unit_Conversions
	(TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) 
	VALUES
	('Drilling_Phase', 'Rig_RT_Above_Datum', 698, 698, 709, 709, 698, 105, 0)

	INSERT INTO tbl_Unit_Conversions
	(TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) 
	VALUES
	('Drilling_Rig', 'Rig_KB_Above_Datum', 698, 698, 709, 709, 698, 105, 0)

	INSERT INTO tbl_Unit_Conversions
	(TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) 
	VALUES
	('Drilling_Rig', 'Rig_RT_Above_Datum', 698, 698, 709, 709, 698, 105, 0)

end


if not exists (select name from sysobjects where name = 'LU_Permit')
begin
	CREATE TABLE [dbo].[LU_Permit]
	(
		[PermitAuto] [uniqueidentifier] NOT NULL,
		[BasinID] [int] NOT NULL,
		[DataSourceID] [uniqueidentifier] NOT NULL,
		[Field] [nvarchar](100) NULL,
		[ShortName] [nvarchar](100) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [PK_LU_Permit] PRIMARY KEY CLUSTERED 
		(
			[PermitAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]

	ALTER TABLE [dbo].[LU_Permit]  WITH CHECK ADD  CONSTRAINT [FK_LU_Permit_LU_Basins] FOREIGN KEY([BasinID], [DataSourceID])
	REFERENCES [dbo].[LU_Basins] ([BasinID], [DataSourceID])

	ALTER TABLE [dbo].[LU_Permit] CHECK CONSTRAINT [FK_LU_Permit_LU_Basins]
end
-----------------------------------------------------------------------------------------------------------------------------------------------------------
-----------------------------------------------------------------------------------------------------------------------------------------------------------


if not exists (select name from sysobjects where name = 'LU_Markers')
begin
	CREATE TABLE [dbo].[LU_Markers]
	(
		[MarkersAuto] [uniqueidentifier] NOT NULL,
		[PermitAuto] [uniqueidentifier] NOT NULL,
		[BasinID] [int] NOT NULL,
		[DataSourceID] [uniqueidentifier] NOT NULL,
		[Field] [nvarchar](100) NULL,
		[ShortName] [nvarchar](100) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [PK_LU_Markers] PRIMARY KEY CLUSTERED 
		(
			[MarkersAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]

	ALTER TABLE [dbo].[LU_Markers]  WITH CHECK ADD  CONSTRAINT [FK_LU_Markers_LU_Basins] FOREIGN KEY([BasinID], [DataSourceID])
	REFERENCES [dbo].[LU_Basins] ([BasinID], [DataSourceID])

	ALTER TABLE [dbo].[LU_Markers] CHECK CONSTRAINT [FK_LU_Markers_LU_Basins]

	ALTER TABLE [dbo].[LU_Markers]  WITH CHECK ADD  CONSTRAINT [FK_LU_Markers_LU_Permit] FOREIGN KEY([PermitAuto])
	REFERENCES [dbo].[LU_Permit] ([PermitAuto])

	ALTER TABLE [dbo].[LU_Markers] CHECK CONSTRAINT [FK_LU_Markers_LU_Permit]
end 


if not exists (select name from sysobjects where name = 'LU_ZoneScheme')
begin
	CREATE TABLE [dbo].[LU_ZoneScheme]
	(
		[ZoneSchemeAuto] [uniqueidentifier] NOT NULL,
		[BasinID] [int] NOT NULL,
		[DataSourceID] [uniqueidentifier] NOT NULL,
		[ZoneSchemeName] [nvarchar](100) NULL,
		[Classification] [nvarchar](100) NULL,
		[ZoneSchemeShortName] [nvarchar](100) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [PK_LU_ZoneScheme] PRIMARY KEY CLUSTERED 
		(
			[ZoneSchemeAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]

	ALTER TABLE [dbo].[LU_ZoneScheme]  WITH CHECK ADD  CONSTRAINT [FK_LU_ZoneScheme_LU_Basins] FOREIGN KEY([BasinID], [DataSourceID])
	REFERENCES [dbo].[LU_Basins] ([BasinID], [DataSourceID])

	ALTER TABLE [dbo].[LU_ZoneScheme] CHECK CONSTRAINT [FK_LU_ZoneScheme_LU_Basins]
end


if not exists (select name from sysobjects where name = 'LU_Zone')
begin
	CREATE TABLE [dbo].[LU_Zone]
	(
		[ZoneAuto] [uniqueidentifier] NOT NULL,
		[ZoneSchemeAuto] [uniqueidentifier] NOT NULL,
		[BasinID] [int] NOT NULL,
		[DataSourceID] [uniqueidentifier] NOT NULL,
		[ZoneName] [nvarchar](100) NULL,
		[ZoneShortName] [nvarchar](100) NULL,
		[DiagnosticSpecies] [nvarchar](100) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [PK_LU_Zone] PRIMARY KEY CLUSTERED 
		(
			[ZoneAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]

	ALTER TABLE [dbo].[LU_Zone]  WITH CHECK ADD  CONSTRAINT [FK_LU_Zone_LU_Basins] FOREIGN KEY([BasinID], [DataSourceID])
	REFERENCES [dbo].[LU_Basins] ([BasinID], [DataSourceID])

	ALTER TABLE [dbo].[LU_Zone] CHECK CONSTRAINT [FK_LU_Zone_LU_Basins]

	ALTER TABLE [dbo].[LU_Zone]  WITH CHECK ADD  CONSTRAINT [FK_LU_Zone_LU_ZoneScheme] FOREIGN KEY([ZoneSchemeAuto])
	REFERENCES [dbo].[LU_ZoneScheme] ([ZoneSchemeAuto])

	ALTER TABLE [dbo].[LU_Zone] CHECK CONSTRAINT [FK_LU_Zone_LU_ZoneScheme]
end


if not exists (select name from sysobjects where name = 'Integrated_Stratigraphy_Table')
begin
	CREATE TABLE [dbo].[Integrated_Stratigraphy_Table]
	(
		[ISAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[StratigraphyType] [char](1) NULL,
		[SourceId] [uniqueidentifier] NOT NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [Integrated_Stratigraphy_Table_PK] PRIMARY KEY NONCLUSTERED 
		(
			[ISAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]


	ALTER TABLE [dbo].[Integrated_Stratigraphy_Table]  WITH NOCHECK ADD  CONSTRAINT [FK_IntegratedStratigraphyTable_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])
	NOT FOR REPLICATION 

	ALTER TABLE [dbo].[Integrated_Stratigraphy_Table] CHECK CONSTRAINT [FK_IntegratedStratigraphyTable_tblSideTrack]

	ALTER TABLE [dbo].[Integrated_Stratigraphy_Table] ADD  CONSTRAINT [DF_Integrated_Stratigraphy_Table_ISAuto]  DEFAULT (newid()) FOR [ISAuto]
end 


if not exists (select name from sysobjects where name = 'Biostratigraphy_Table')
begin
	CREATE TABLE [dbo].[Biostratigraphy_Table]
	(
		[BAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[UserSetID] [int] NOT NULL,
		[Seq] [int] NULL,
		[BasinID] [int] NULL,
		[ZoneAuto] [uniqueidentifier] NULL,
		[Depth_Prognosis_MD] [float] NULL,
		[Depth_Prognosis_TVD] [float] NULL,
		[Depth_Prognosis_TVDSS] [float] NULL,
		[Actual_Prognosis_MD] [float] NULL,
		[Actual_Prognosis_TVD] [float] NULL,
		[Actual_Prognosis_TVDSS] [float] NULL,
		[Depth_Bottom_Prognosis_MD] [float] NULL,
		[Depth_Bottom_Prognosis_TVD] [float] NULL,
		[Depth_Bottom_Prognosis_TVDSS] [float] NULL,
		[Actual_Bottom_Prognosis_MD] [float] NULL,
		[Actual_Bottom_Prognosis_TVD] [float] NULL,
		[Actual_Bottom_Prognosis_TVDSS] [float] NULL,
		[ThicknessTVT] [float] NULL,
		[ThicknessMD] [float] NULL,
		[ShowFormationLabel] [float] NULL,
		[ShowDepthLine] [float] NULL,
		[Picks_Based_On] [nvarchar](50) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [Biostratigraphy_Table_PK] PRIMARY KEY NONCLUSTERED 
		(
			[BAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[Biostratigraphy_Table]  WITH NOCHECK ADD  CONSTRAINT [FK_BiostratigraphyTable_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])
	NOT FOR REPLICATION 

	ALTER TABLE [dbo].[Biostratigraphy_Table] CHECK CONSTRAINT [FK_BiostratigraphyTable_tblSideTrack]

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Bottom_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Bottom_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Depth_Bottom_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Bottom_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Bottom_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'Actual_Bottom_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'ThicknessMD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Biostratigraphy_Table',	'ThicknessTVT',	698,	698,	709,	709,	698,	105,	0)
end 


if not exists (select name from sysobjects where name = 'Markers_Table')
begin
	CREATE TABLE [dbo].[Markers_Table]
	(
		[MAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[UserSetID] [int] NOT NULL,
		[Seq] [int] NULL,
		[BasinID] [int] NULL,
		[MarkersAuto] [uniqueidentifier] NOT NULL,
		[Depth_Prognosis_MD] [float] NULL,
		[Depth_Prognosis_TVD] [float] NULL,
		[Depth_Prognosis_TVDSS] [float] NULL,
		[Actual_Prognosis_MD] [float] NULL,
		[Actual_Prognosis_TVD] [float] NULL,
		[Actual_Prognosis_TVDSS] [float] NULL,
		[ThicknessTVT] [float] NULL,
		[ThicknessMD] [float] NULL,
		[ShowFormationLabel] [float] NULL,
		[ShowDepthLine] [float] NULL,
		[Picks_Based_On] [nvarchar](50) NULL,
		[Comments] [ntext] NULL,
		CONSTRAINT [Markers_Table_PK] PRIMARY KEY NONCLUSTERED 
		(
			[MAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[Markers_Table]  WITH NOCHECK ADD  CONSTRAINT [FK_MarkersTable_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])
	NOT FOR REPLICATION 

	ALTER TABLE [dbo].[Markers_Table] CHECK CONSTRAINT [FK_MarkersTable_tblSideTrack]

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Depth_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Depth_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Depth_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Actual_Prognosis_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Actual_Prognosis_TVD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'Actual_Prognosis_TVDSS',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'ThicknessMD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Markers_Table',	'ThicknessTVT',	698,	698,	709,	709,	698,	105,	0)
end 

----AP6: ini ngga pakai statement if not exists (select name from sysobjects where name = 'xxxxxx')------------------------------------
if not exists (select name from sysobjects where name = 'Well_Plug_Completed')
begin
	CREATE TABLE [dbo].[LU_Element_Dictionary]
	(
		[Element_Id] [int] IDENTITY(1,1) NOT NULL,
		[DataSourceID] [uniqueidentifier] NOT NULL,
		[Element_Type_Id] [int] NOT NULL,
		[Long_Desc] [nvarchar](50) NULL,
		[Short_Desc] [nvarchar](50) NULL,
		[Element_Seq] [int] NULL,
		[BM_filepath] [nvarchar](100) NULL,
		CONSTRAINT [PK_LU_Element_Dictionary] PRIMARY KEY CLUSTERED 
		(
			[Element_Id] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]
end 

--------AP7: ini mestinya sysobjects 'Well_Plug_Completed' bukan 'Markers_Table')------------------------------------
if not exists (select name from sysobjects where name = 'Well_Plug_Completed')
begin
	CREATE TABLE [dbo].[Well_Plug_Completed]
	(
		[PCAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[CompletionDescription] [nvarchar](125) NULL,
		[FinalFlowRate] [nvarchar](125) NULL,
		CONSTRAINT [PK_Well_Plug_Completed] PRIMARY KEY CLUSTERED 
		(
			[PCAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]
	
	CREATE UNIQUE NONCLUSTERED INDEX [IX_Well_Plug_Completed] ON [dbo].[Well_Plug_Completed] 
	(
		[HoleId] ASC
	)
	WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, SORT_IN_TEMPDB = OFF, IGNORE_DUP_KEY = OFF, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	
	EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed', @level2type=N'COLUMN',@level2name=N'PCAuto'
	EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Held information about well that Status=COMPLETED.' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed'
end

if not exists (select name from sysobjects where name = 'Well_Plug_Completed_Detail')
begin
	CREATE TABLE [dbo].[Well_Plug_Completed_Detail]
	(
		[PCDAuto] [uniqueidentifier] NOT NULL,
		[PCAuto] [uniqueidentifier] NOT NULL,
		[Seq] [int] NULL,
		[Interval_Number] [int] NULL,
		[Top_MD] [float] NULL,
		[Bottom_MD] [float] NULL,
		[Thickness_MD] [float] NULL,
		[Comments] [nvarchar](100) NULL,
		[Element_ID] [int] NULL,
		[ShowOnWellsketch] [bit] NULL
		CONSTRAINT [PK_Well_Plug_Completed_Detail] PRIMARY KEY CLUSTERED 
		(
			[PCDAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
	)	ON [PRIMARY]
	
	--REMARK KARENA TIDAK ADA FIELD SHOWTOP DAN SHOWBOTTOM YFC20210722
	--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Show top line in Wellsketch' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'ShowTop'
	--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Show bottom line in Wellsketch' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'ShowBottom'
	--REMARK KARENA TIDAK ADA FIELD SHOWTOP DAN SHOWBOTTOM YFC20210722

	EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Limit to 25 words' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'Comments'
	EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'see Well_Plug_Completed table' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail'
	
	--REMARK KARENA TIDAK ADA FIELD SHOWTOP DAN SHOWBOTTOM YFC20210722
	--ALTER TABLE [dbo].[Well_Plug_Completed_Detail] ADD  CONSTRAINT [DF_Well_Plug_Completed_Detail_ShowTop]  DEFAULT ((0)) FOR [ShowTop]
	--ALTER TABLE [dbo].[Well_Plug_Completed_Detail] ADD  CONSTRAINT [DF_Well_Plug_Completed_Detail_ShowBottom]  DEFAULT ((0)) FOR [ShowBottom]
	--REMARK KARENA TIDAK ADA FIELD SHOWTOP DAN SHOWBOTTOM YFC20210722

	ALTER TABLE [dbo].[Well_Plug_Completed_Detail]  WITH CHECK ADD  CONSTRAINT [FK_Well_Plug_Completed_Detail_Well_Plug_Completed] FOREIGN KEY([PCAuto])
	REFERENCES [dbo].[Well_Plug_Completed] ([PCAuto])
	
	ALTER TABLE [dbo].[Well_Plug_Completed_Detail] CHECK CONSTRAINT [FK_Well_Plug_Completed_Detail_Well_Plug_Completed]
	
	ALTER TABLE [dbo].[Well_Plug_Completed]  WITH CHECK ADD  CONSTRAINT [FK_Well_Plug_Completed_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])
	
	ALTER TABLE [dbo].[Well_Plug_Completed] CHECK CONSTRAINT [FK_Well_Plug_Completed_tblSideTrack]
	
	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) 
	VALUES
	('Well_Plug_Completed_Detail',	'Bottom_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) 
	VALUES
	('Well_Plug_Completed_Detail',	'Top_MD',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) 
	VALUES
	('Well_Plug_Completed_Detail',	'Thickness_MD',	698,	698,	709,	709,	698,	105,	0 )
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'WLPView_PlotSeries' and C.name = 'AxisColor')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'AxisColor', 'int null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'AxisLineStyle', 'tinyint null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'AxisTickMark', 'tinyint null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'Decimals', 'tinyint null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'LogScale', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'AxisMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'AxisMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'Unit', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'MinorUnit', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'MinorAxisColor', 'int null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'MinorAxisLineStyle', 'tinyint null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'MinorAxisTickMark', 'tinyint null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'ReverseAxis', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'ShowGridlines', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'ShowMinorGridlines', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'ShowScale', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'WLPView_PlotSeries', 'FontID', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE WLPView_PlotSeries
			ADD AxisColor int null,
			AxisLineStyle tinyint null,
			AxisTickMark tinyint null,
			Decimals tinyint null,
			LogScale bit null,
			AxisMax float null,
			AxisMin float null,
			Unit float null,
			MinorUnit float null,
			MinorAxisColor int null,
			MinorAxisLineStyle tinyint null,
			MinorAxisTickMark tinyint null,
			ReverseAxis bit null,
			ShowGridlines bit null,
			ShowMinorGridlines bit null,
			ShowScale bit null,
			FontID uniqueidentifier null
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select name from sysobjects where name = 'FTiR_Other')
begin
	CREATE TABLE [dbo].[FTiR_Other]
	(
		[FOAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[Source] [nvarchar](10) NOT NULL,
		[FromDepth] [float] NOT NULL,
		[ToDepth] [float] NOT NULL,
		[Comments] [ntext] NULL,
		[Name] [nvarchar](25) NULL,
		[Lithology] [int] NULL,
		[Lithology_Qualifier] [int] NULL,
		[LithologyName] [nvarchar](50) NULL,
		[BulkTest] [bit] NULL,
		CONSTRAINT [PK_FTiR_Other] PRIMARY KEY CLUSTERED 
		(	
			[FOAuto] ASC
		)
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
		)	ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[FTiR_Other]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_Other_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[FTiR_Other] CHECK CONSTRAINT [FK_FTiR_Other_tblSideTrack]
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'FTiR_Other' and C.name = 'Lithology')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'FTiR_Other', 'Lithology', 'int null', 'all', null, 0, 0
		exec sp_repladdcolumn 'FTiR_Other', 'Lithology_Qualifier', 'int null', 'all', null, 0, 0
		exec sp_repladdcolumn 'FTiR_Other', 'LithologyName', 'nvarchar(50) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'FTiR_Other', 'BulkTest', 'bit null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'FTiR_Sample', 'DefinitiveAnalysis', 'bit null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE dbo.FTiR_Other 
		ADD Lithology	int	NULL, 
			Lithology_Qualifier	int NULL, 
			LithologyName	nvarchar(50) NULL, 
			BulkTest	bit NULL

		ALTER TABLE dbo.FTiR_Sample 
			ADD DefinitiveAnalysis bit NULL
	end

	if @@error <> 0
	begin
		rollback tran
		return
	end
end


if not exists (select name from sysobjects where name = 'FTiR_DataAll')
begin
	CREATE TABLE [dbo].[FTiR_DataAll]
	(
		[FDAAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[IdHeader] [uniqueidentifier] NOT NULL,
		[IdDetail] [uniqueidentifier] NOT NULL,
		[Source] [nvarchar](10) NULL,
		[Name] [nvarchar](25) NULL,
		[FromDepth] [float] NULL,
		[ToDepth] [float] NULL,
		[Lithology] [int] NULL,
		[Lithology_Qualifier] [int] NULL,
		[LithologyName] [nvarchar](100) NULL,
		[Comments] [ntext] NULL,
		[Ca] [int] NULL,
		[Mg] [int] NULL,
		[WHAuto] [uniqueidentifier] NULL,
		[WRAuto] [uniqueidentifier] NULL,
		[Toolstring] [nvarchar](75) NULL,
		[No] [float] NULL,
		[CoringTime] [float] NULL,
		[FTAuto] [uniqueidentifier] NULL,
		[BitTravel] [float] NULL,
		[Cut] [float] NULL,
		[CutLength] [float] NULL,
		[RecLengthCore] [float] NULL, 
		[RecLength] [float] NULL, 
		[RecQuality] [nvarchar](25) NULL,
		[SepDisk] [bit] NULL,
		[SepDiskType] [nvarchar](50) NULL,
		[ShotNo] [float] NULL, 
		[BulletType] [nvarchar](25) NULL,
		[RingSize] [nvarchar](15) NULL,
		[ChargeSize] [float] NULL,
		[ChargeType] [nvarchar](25) NULL,
		[GR] [float] NULL,
		[Sonic] [float] NULL,
		[CaliperSize] [float] NULL,
		[ExpectedLitho] [nvarchar](50) NULL,
		[ShotType] [nvarchar](25) NULL,
		[WireLength] [float] NULL,
		[TensionPull] [float] NULL,
		[Result] [nvarchar](25) NULL,
		[HoleSize] [float] NULL,
		[ChipNo] [int] NULL,
		[CoreDiameter] [float] NULL,
		[BulkTest] [bit] NULL,
		CONSTRAINT [PK_FTiR_DataAll] PRIMARY KEY CLUSTERED 
		(
			[FDAAuto] ASC
		)	
		WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
		)	ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[FTiR_DataAll]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_DataAll_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])
	
	ALTER TABLE [dbo].[FTiR_DataAll] CHECK CONSTRAINT [FK_FTiR_DataAll_tblSideTrack]
	
	
	----YFC 20211125 - UPDATE FTIR OTHER AND FTIR DATA ALL===========================================================
	--DECLARE @FOAuto uniqueidentifier
	--DECLARE @HoleId uniqueidentifier
	--DECLARE @Source nvarchar(10)
	--DECLARE @FromDepth float
	--DECLARE @ToDepth float
	--DECLARE @Comments nvarchar(255)
	--DECLARE @Name nvarchar(25)

	--DECLARE @FDAAuto uniqueidentifier
	--DECLARE @IdDetail uniqueidentifier


	--DECLARE MY_CURSOR CURSOR 
	--	LOCAL STATIC READ_ONLY FORWARD_ONLY
	--FOR 
	--SELECT FOAuto, HoleId, Source, FromDepth, ToDepth, Comments, Name FROM ftir_other ORDER BY FOAuto ASC
	--OPEN MY_CURSOR
	--FETCH NEXT FROM MY_CURSOR INTO @FOAuto, @HoleId, @Source, @FromDepth, @ToDepth, @Comments, @Name
	--WHILE @@FETCH_STATUS = 0
	--BEGIN 
	--	INSERT INTO FTiR_DataAll (FDAAuto, HoleId, IdHeader, IdDetail, Source, Name, FromDepth, ToDepth, Comments, Lithology, Lithology_Qualifier, LithologyName, BulkTest)
	--	VALUES (NEWID(), @HoleId, @FOAuto, @FOAuto, @Source,  @Name, @FromDepth, @ToDepth, @Comments, -1, -1, '', 0)  
	    
	--	FETCH NEXT FROM MY_CURSOR INTO @FOAuto, @HoleId, @Source, @FromDepth, @ToDepth, @Comments, @Name
	--END
	--CLOSE MY_CURSOR
	--DEALLOCATE MY_CURSOR


	--DECLARE MY_CURSOR CURSOR 
	--	LOCAL STATIC READ_ONLY FORWARD_ONLY
	--FOR 
	--SELECT FDAAuto, IdDetail FROM FTiR_DataAll ORDER BY IdDetail ASC
	--OPEN MY_CURSOR
	--FETCH NEXT FROM MY_CURSOR INTO @FDAAuto, @IdDetail
	--WHILE @@FETCH_STATUS = 0
	--BEGIN 
	--	UPDATE FTiR_Sample SET SourceId = @FDAAuto WHERE SourceId = @IdDetail
	    
	--	FETCH NEXT FROM MY_CURSOR INTO @FDAAuto, @IdDetail
	--END
	--CLOSE MY_CURSOR
	--DEALLOCATE MY_CURSOR
	----YFC 20211125 - UPDATE FTIR OTHER AND FTIR DATA ALL===========================================================
	
end



--ADD YFC 20211125 WELL CASING TABLE FIELD Test_Depth_TVDRT ==================================
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Casing_Table' and C.name = 'Test_Depth_TVDRT')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Casing_Table', 'Test_Depth_TVDRT', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE [dbo].[Well_Casing_Table]
		  ADD [Test_Depth_TVDRT] [float] NULL
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end

	--------ADD FIELD Casing Depth in Table Well Casing Table di tblConvertions ------------------------------------------------------------------------------
	IF NOT EXISTS(SELECT [TableName] FROM [dbo].[tbl_Unit_Conversions] WHERE TableName = 'Well_Casing_Table' and FieldName = 'Casing_Depth')
	BEGIN
		INSERT INTO [dbo].[tbl_Unit_Conversions]
			   ([TableName] ,[FieldName], [InternalUnits_Id], [MetricUnits_Id], [ImperialUnits_Id], [API_Units_Id], [CustomUnits_Id], [Unit_Cat_Id], [HasNoUnits])
		VALUES
			   ('Well_Casing_Table', 'Casing_Depth', 698, 698, 709, 709, 698, 105, 0)
	END 	
	
	--------ADD FIELD Test_Depth_TVDRT in Table Well Casing Table di tblConvertions ------------------------------------------------------------------------------
	INSERT INTO tbl_Unit_Conversions 
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES 
		('Well_Casing_Table',	'Test_Depth_TVDRT',	698,	698,	709,	709,	698,	105,	0)

	INSERT INTO tbl_Unit_Conversions 
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES 
		('Well_Casing_Table',	'Test_Depth_TVD',	698,	698,	709,	709,	698,	105,	0)
end
--ADD YFC 20211125 WELL CASING TABLE FIELD Test_Depth_TVDRT ==================================


--YFC 20211125 - UPDATE TABLE LU GEODETIC DATUM===========================================================
UPDATE LU_Geodetic_Datum
  SET Geodetic_Datum = 'NAD83, GDA94, GDA2020'
  WHERE Datum_ID = 65 AND Geodetic_Datum = 'NAD83, GDA94'
--YFC 20211125 - UPDATE TABLE LU GEODETIC DATUM===========================================================

-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

--UPDATE ftir_other SET lithology = -1, lithology_qualifier = -1, lithologyname = '', bulktest = 0

--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed', @level2type=N'COLUMN',@level2name=N'PCAuto'
--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Held information about well that Status=COMPLETED.' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed'

--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Show top line in Wellsketch' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'ShowTop'
--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Show bottom line in Wellsketch' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'ShowBottom'
--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'Limit to 25 words' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail', @level2type=N'COLUMN',@level2name=N'Comments'
--EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'see Well_Plug_Completed table' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'Well_Plug_Completed_Detail'
GO




