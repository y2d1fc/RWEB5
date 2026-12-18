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
		and DBVer_Minor = 14 
		and ( DBVer_Build = 0 OR DBVer_Build = 1 OR DBVer_Build = 2 OR DBVer_Build = 3)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


--FOR INTERPRETIVE LITHOLOGY
if not exists (select name from sysobjects where name = 'Interpretive_Lithology_Table')
begin

	CREATE TABLE [dbo].[Interpretive_Lithology_Table](
		[COAuto] [uniqueidentifier] NOT NULL,
		[HoleId] [uniqueidentifier] NOT NULL,
		[UserId] [uniqueidentifier] NOT NULL,
		[TopDepth] [float] NOT NULL,
		[BottomDepth] [float] NOT NULL,
		[Lithology] [int] NOT NULL,
		[Visible] [bit] NOT NULL,
	PRIMARY KEY CLUSTERED 
	(
		[COAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]


	ALTER TABLE [dbo].[Interpretive_Lithology_Table]  WITH CHECK ADD  CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[Interpretive_Lithology_Table] CHECK CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack]

  	insert into tbl_Unit_Conversions
  	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
  	values ('Interpretive_Lithology_Table', 'TopDepth', 698, 698, 709, 709, 698, 105, 0)
  
  	insert into tbl_Unit_Conversions
  	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
  	values ('Interpretive_Lithology_Table', 'BottomDepth', 698, 698, 709, 709, 698, 105, 0)
  
end

--FIX INTERPRETIVE TABLE
if not exists (select * from sysobjects where name = 'FK_Interpretive_Lithology_Table_tblSideTrack')
begin

	ALTER TABLE [dbo].[Interpretive_Lithology_Table]  WITH CHECK ADD  CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[Interpretive_Lithology_Table] CHECK CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack]

end

if not exists (select name from sysobjects where name = 'Interpretive_Lithology_State')
begin
	CREATE TABLE [dbo].[Interpretive_Lithology_State](
		[ILAuto] [uniqueidentifier] NOT NULL,
		[IsLocked] [bit] NOT NULL,
		[LockedBy] [uniqueidentifier] NOT NULL,
	 CONSTRAINT [PK_Interpretive_Lithology_State] PRIMARY KEY CLUSTERED 
	(
		[ILAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]

	ALTER TABLE [dbo].[Interpretive_Lithology_State] ADD  CONSTRAINT [DF_Interpretive_Lithology_State_IsLocked]  DEFAULT ((0)) FOR [IsLocked]
end


-- FTiR
if not exists (select name from sysobjects where name = 'Well_FTIR')
begin
	CREATE TABLE [dbo].[Well_FTIR](
		[WFTIRAuto] [uniqueidentifier] ROWGUIDCOL  NOT NULL,
		[HoleID] [uniqueidentifier] NOT NULL,
		[Depth] [float] NULL,
		[Lithology] [int] NULL,
		[Apatite] [float] NULL,
		[Aromatic] [float] NULL,
		[Calcite] [float] NULL,
		[Chlorite] [float] NULL,
		[Clay] [float] NULL,
		[Dolomite] [float] NULL,
		[Illite] [float] NULL,
		[Kaolin] [float] NULL,
		[Kfeldspar] [float] NULL,
		[Plagioclase] [float] NULL,
		[Quartz] [float] NULL,
		[Siderite] [float] NULL,
		[Smectite] [float] NULL,
		[Toc] [float] NULL,
	 CONSTRAINT [PK_Well_FTIR] PRIMARY KEY CLUSTERED 
	(
		[WFTIRAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]

	ALTER TABLE [dbo].[Well_FTIR]  WITH CHECK ADD  CONSTRAINT [FK_Well_FTIR_tblSideTrack] FOREIGN KEY([HoleID])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[Well_FTIR] CHECK CONSTRAINT [FK_Well_FTIR_tblSideTrack]

	insert into tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	values ('Well_FTIR', 'Depth', 698, 698, 709, 709, 698, 105, 0)

end

-- PE Zones
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Wireline_Pressure_Data_Table' and C.name = 'Zones')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'Zones', 'nvarchar(50) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Wireline_Pressure_Data_Table ADD Zones nvarchar(50) NULL
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end


-- PE Gradient
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'WLPView_Gradient' and C.name = 'Options')
begin

	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'WLPView_Gradient', 'Options', 'nvarchar(10) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE WLPView_Gradient ADD Options nvarchar(10) NULL
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end

end


--FTiR Data
if not exists (Select * from [LU_Litho_Dictionary] where [DataSourceID]='EB77739C-B17D-11D5-A285-000039DC3080' 
	AND [Litho_Type_Id]=40 AND [Long_Desc]='Dolomitic Claystone')
begin
		INSERT INTO [LU_Litho_Dictionary]
			([DataSourceID], [Litho_Type_Id], [Long_Desc], [Short_Desc], [Litho_Seq])
		VALUES
			('EB77739C-B17D-11D5-A285-000039DC3080', 40,'Dolomitic Claystone','DolClay', 0)
end

if not exists (Select * from [LU_Litho_Dictionary] where [DataSourceID]='EB77739C-B17D-11D5-A285-000039DC3080' 
	AND [Litho_Type_Id]=40 AND [Long_Desc]='Dolomitic Siltstone')
begin
		INSERT INTO [LU_Litho_Dictionary]
			([DataSourceID], [Litho_Type_Id], [Long_Desc], [Short_Desc], [Litho_Seq])
		VALUES
			('EB77739C-B17D-11D5-A285-000039DC3080', 40,'Dolomitic Siltstone','DolSilt', 0)
end

if not exists (Select * from [LU_Litho_Dictionary] where [DataSourceID]='EB77739C-B17D-11D5-A285-000039DC3080' 
	AND [Litho_Type_Id]=40 AND [Long_Desc]='Dolomitic Sandstone')
begin
		INSERT INTO [LU_Litho_Dictionary]
			([DataSourceID], [Litho_Type_Id], [Long_Desc], [Short_Desc], [Litho_Seq])
		VALUES
			('EB77739C-B17D-11D5-A285-000039DC3080', 40,'Dolomitic Sandstone','DolSand', 0)
end




-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO