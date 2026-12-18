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
declare	@newDBVer_Minor int set @newDBVer_Minor = 15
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
		and ( DBVer_Build = 0)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

--FIX INTERPRETIVE TABLE
if not exists (select * from sysobjects where name = 'FK_Interpretive_Lithology_Table_tblSideTrack')
begin

	ALTER TABLE [dbo].[Interpretive_Lithology_Table]  WITH CHECK ADD  CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[Interpretive_Lithology_Table] CHECK CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack]

end

--FOR FTIR 1.0.0
if not exists (select name from sysobjects where name = 'FTiR_Sample')
begin

	CREATE TABLE [dbo].[FTiR_Sample](
		[FSAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[Source] [nvarchar](10) NOT NULL,
		[SourceId] [uniqueidentifier] NOT NULL,
		[WFTIRAuto] [uniqueidentifier] NULL,
		[Filename] [nvarchar](200) NULL,
	 CONSTRAINT [PK_FTiR_Sample] PRIMARY KEY CLUSTERED 
	(
		[FSAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]


	ALTER TABLE [dbo].[FTiR_Sample]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_Sample_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[FTiR_Sample] CHECK CONSTRAINT [FK_FTiR_Sample_tblSideTrack]


	ALTER TABLE [dbo].[FTiR_Sample]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_Sample_Well_FTIR] FOREIGN KEY([WFTIRAuto])
	REFERENCES [dbo].[Well_FTIR] ([WFTIRAuto])

	ALTER TABLE [dbo].[FTiR_Sample] CHECK CONSTRAINT [FK_FTiR_Sample_Well_FTIR]
  	
  
end

if not exists (select name from sysobjects where name = 'FTiR_Report')
begin
	CREATE TABLE [dbo].[FTiR_Report](
		[FRAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[Introduction] [ntext] NULL,
		[Mineralogy] [ntext] NULL,
		[MineralogyTable] [bit] NULL,
		[MineralogyChart] [bit] NULL,
		[MineralogyPlots] [bit] NULL,
		[Organics] [ntext] NULL,
		[OrganicsTable] [bit] NULL,
		[OrganicsChart] [bit] NULL,
		[OrganicsPlots] [bit] NULL,
		[Brittleness] [ntext] NULL,
		[BrittlenessTable] [bit] NULL,
		[BrittlenessChart] [bit] NULL,
		[BrittlenessPlots] [bit] NULL,
		[Summary] [ntext] NULL,
		[Methodology] [ntext] NULL,
		[ThermalMaturity] [ntext] NULL,
		[Results] [ntext] NULL,
		[Conclusions] [ntext] NULL,
	 CONSTRAINT [PK_FTiR_Report] PRIMARY KEY CLUSTERED 
	(
		[FRAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[FTiR_Report]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_Report_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[FTiR_Report] CHECK CONSTRAINT [FK_FTiR_Report_tblSideTrack]

end


-- FTiR
if not exists (select name from sysobjects where name = 'FTiR_Other')
begin
	CREATE TABLE [dbo].[FTiR_Other](
		[FOAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[Source] [nvarchar](10) NOT NULL,
		[FromDepth] [float] NOT NULL,
		[ToDepth] [float] NOT NULL,
		[Comments] [ntext] NULL,
		[Name] [nvarchar](25) NULL,
	 CONSTRAINT [PK_FTiR_Other] PRIMARY KEY CLUSTERED 
	(
		[FOAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	ALTER TABLE [dbo].[FTiR_Other]  WITH CHECK ADD  CONSTRAINT [FK_FTiR_Other_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[FTiR_Other] CHECK CONSTRAINT [FK_FTiR_Other_tblSideTrack]


  	insert into tbl_Unit_Conversions 
  	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
  	values
  	('FTiR_Other', 'FromDepth', 698, 698, 709, 709, 698, 105, 0)
  
  	insert into tbl_Unit_Conversions 
  	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
  	values
  	('FTiR_Other', 'ToDepth', 698, 698, 709, 709, 698, 105, 0)

end

if exists (select name from sysobjects where name = 'WLPView_Attribute')
begin

	if @isPublisher = 1
	begin
		exec sp_repladdcolumn @Source_object = 'WLPView_Attribute', @column='GraphType', @typetext = 'int NOT NULL default 0'
	end
	else
	begin
		ALTER TABLE WLPView_Attribute 
		ADD GraphType INT NOT NULL
		CONSTRAINT DF_WLPView_Attribute_GraphType DEFAULT ((0))
	end 

end

-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO