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
set @isPublisher = 0
if OBJECT_ID('sysreplservers') is not null
	set @isPublisher = 1


-----------------------------------------------------------
--Updating RWeb Version
-----------------------------------------------------------
if exists (select name from sysobjects where name = 'tblAdmin')
begin
	update tblAdmin set 
		DBVer_major = 5, DBVer_minor = 13, DBVer_Build = 0 
	where DBVer_major = 5 and DBVer_Minor = 12 and ( DBVer_Build = 1 OR DBVer_Build = 2 )
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 



-- add new fields on Well_Table
if exists (select name from sysobjects where name = 'Well_Table')
begin

	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Table', 'Logger_TD', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Table', 'Logger_TVDSS', 'float null', 'all', null, 0, 0
	end
	else
	begin
		Alter Table Well_Table
			add Logger_TD float null, Logger_TVDSS float null
	end
	if @@error <> 0
	begin
		rollback tran
		return
	end
end


-- add new fields on Gas_Table
if exists (select name from sysobjects where name = 'Gas_Table')
begin

	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Gas_Table', 'CO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinCO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxCO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'H2S', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MinH2S', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Gas_Table', 'MaxH2S', 'float null', 'all', null, 0, 0
	end
	else
	begin
		Alter Table Gas_Table
			add CO2 float null, H2S float null,
			MinCO2 float null, MinH2S float null,
			MaxCO2 float null, MaxH2S float null
	end
	if @@error <> 0
	begin
		rollback tran
		return
	end
end


-- add new fields on tblMLGasData
if exists (select name from sysobjects where name = 'tblMLGasData')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'tblMLGasData', 'CO2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'tblMLGasData', 'H2S', 'float null', 'all', null, 0, 0
	end
	else
	begin
		Alter Table tblMLGasData 
			add CO2 float null, H2S float null
	end 
	if @@error <> 0
	begin
		rollback tran
		return
	end
end


-- insert new data on tbl_Unit_Conversion
if exists (select name from sysobjects where name = 'tbl_Unit_Conversions')
begin
	-- Well_Table@Logger_TD
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Well_Table' and FieldName = 'Logger_TD')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Well_Table', 'Logger_TD', 698, 698, 709, 709, 698, 105, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end


	-- Well_Table@Logger_TVDSS
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Well_Table' and FieldName = 'Logger_TVDSS')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Well_Table', 'Logger_TVDSS', 698, 698, 709, 709, 698, 105, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end


	-- Gas_Table@CO2
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'CO2')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'CO2', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end


	-- Gas_Table@MinCO2
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'MinCO2')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'MinCO2', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end



	-- Gas_Table@MaxCO2
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'MaxCO2')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'MaxCO2', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end




	-- Gas_Table@H2S
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'H2S')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'H2S', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end



	-- Gas_Table@MinH2S
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'MinH2S')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'MinH2S', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end



	-- Gas_Table@MaxH2S
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'Gas_Table' and FieldName = 'MaxH2S')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('Gas_Table', 'MaxH2S', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end



	-- tblMLGasdata@CO2
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'tblMLGasdata' and FieldName = 'CO2')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('tblMLGasdata', 'CO2', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end


	-- tblMLGasdata@H2S
	if not exists (select TableName from tbl_Unit_Conversions where
		TableName = 'tblMLGasdata' and FieldName = 'H2S')
		Insert into tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id,
			ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits) values 
			('tblMLGasdata', 'H2S', 1636, 1636, 1636, 1636, 1636, 249, 0)

	if @@error <> 0
	begin
		rollback tran
		return
	end


end


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO