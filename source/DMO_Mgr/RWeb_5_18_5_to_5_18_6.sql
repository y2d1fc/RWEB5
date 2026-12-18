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
declare	@newDBVer_Build int set @newDBVer_Build = 6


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
		and ( DBVer_Build = 5)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Table' and C.name = 'Total_Days_from_Spud')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Table', 'Total_Days_from_Spud', 'numeric(19,6) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'Total_Days_on_Well', 'numeric(19,6) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Well_Table
		ADD Total_Days_from_Spud numeric(19,6) null
			, Total_Days_on_Well numeric(19,6) null
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'MR_Biostratigraphy_Table' and C.name = 'Top_Depth_TVDRT')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'MR_Biostratigraphy_Table', 'Top_Depth_TVDRT', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MR_Biostratigraphy_Table', 'Bottom_Depth_TVDRT', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE MR_Biostratigraphy_Table
		ADD Top_Depth_TVDRT float null
			, Bottom_Depth_TVDRT float null
	end 

	if @@error <> 0
	begin
		rollback tran
		return
	end

	INSERT INTO tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MR_Biostratigraphy_Table',	'Top_Depth_TVDRT',	698,	698,	709,	709,	698,	105,	0)
	
	
	INSERT INTO tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MR_Biostratigraphy_Table',	'Bottom_Depth_TVDRT',	698,	698,	709,	709,	698,	105,	0)	
end


--CREATE DECIMAL DIGITS TABLE--
if not exists (select name from sysobjects where name = 'tbl_Decimal_Digits')
begin
	CREATE TABLE [dbo].[tbl_Decimal_Digits](
		[TableName] [nvarchar](50) NOT NULL,
		[FieldName] [nvarchar](50) NOT NULL,
		[Project_ID] [uniqueidentifier] NOT NULL,
		[Metric] [int] NULL,
		[Imperial] [int] NULL,
		[API] [int] NULL,
		[Custom] [int] NULL,
	 CONSTRAINT [PK_tbl_Decimal_Digits] PRIMARY KEY CLUSTERED 
	(
		[TableName] ASC,
		[FieldName] ASC,
		[Project_ID] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]

	
	ALTER TABLE [dbo].[tbl_Decimal_Digits]  WITH CHECK ADD  CONSTRAINT [FK_tbl_Decimal_Digits_tbl_Decimal_Digits] FOREIGN KEY([TableName], [FieldName], [Project_ID])
	REFERENCES [dbo].[tbl_Decimal_Digits] ([TableName], [FieldName], [Project_ID])
	
	ALTER TABLE [dbo].[tbl_Decimal_Digits] CHECK CONSTRAINT [FK_tbl_Decimal_Digits_tbl_Decimal_Digits]
	
	ALTER TABLE [dbo].[tbl_Decimal_Digits]  WITH CHECK ADD  CONSTRAINT [FK_tbl_Decimal_Digits_Well_Projects] FOREIGN KEY([Project_ID])
	REFERENCES [dbo].[Well_Projects] ([Project_ID])
	
	ALTER TABLE [dbo].[tbl_Decimal_Digits] CHECK CONSTRAINT [FK_tbl_Decimal_Digits_Well_Projects]
end
	

-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================


	


