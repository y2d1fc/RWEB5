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
declare	@newDBVer_Build int set @newDBVer_Build = 2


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
		and ( DBVer_Build = 1)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select name from sysobjects where name = 'LWD_Pressure_Header_Table')
begin
	CREATE TABLE [dbo].[LWD_Pressure_Header_Table](
		[WPHAuto] [uniqueidentifier] NOT NULL,
		[WRAuto] [uniqueidentifier] NOT NULL,
		[Tool_Type] [nvarchar](25) NULL,
		[Probe_Type] [nvarchar](25) NULL,
		[Tool_Configuration] [nvarchar](100) NULL,
		[Probe_Diameter] [float] NULL,
		[Quartz_Gauge_Type] [nvarchar](50) NULL,
		[Strain_Gauge_Type] [nvarchar](50) NULL,
		[Comments] [ntext] NULL,
	 CONSTRAINT [LWDPressureHeaderTable_PK] PRIMARY KEY NONCLUSTERED 
	(
		[WPHAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

	
	ALTER TABLE [dbo].[LWD_Pressure_Header_Table]  WITH NOCHECK ADD  CONSTRAINT [LWD_Pressure_Header__FK00] FOREIGN KEY([WRAuto])
	REFERENCES [dbo].[LWD_HEADER] ([LWDHeader_ID])
	NOT FOR REPLICATION 
	
	ALTER TABLE [dbo].[LWD_Pressure_Header_Table] CHECK CONSTRAINT [LWD_Pressure_Header__FK00]

	ALTER TABLE [dbo].[LWD_Pressure_Header_Table] ADD  CONSTRAINT [DF_LWD_Pressure_Header_Table_WPHAuto]  DEFAULT (newid()) FOR [WPHAuto]

end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Wireline_Pressure_Data_Table' and C.name = 'WellDeviation')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'WellDeviation', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestRate1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestVol1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestDuration1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestRate2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestVol2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PretestDuration2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'AnnualPressureBefore', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'AnnualPressureAfter', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'InitialDrawDownPressure', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeatDrawDownPressure1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeatDrawDownPressure2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'TotalTestTime', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'TimeSinceDrilled', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'MudWeight', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'FinalTemperature', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'SixSecSlope', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'ProbeOrientation', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'CirculationRate', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'PumpStatus', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'TestType', 'nvarchar(50) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'QualityBitBestTest', 'nvarchar(50) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'NumberBestTest', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'TestTypeRemark', 'nvarchar(100) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'ResultRemark', 'nvarchar(150) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'InitialFormationEMW', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeatFormationEMW1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeatFormationEMW2', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeateFormationPressure1', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Pressure_Data_Table', 'RepeateFormationPressure2', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Wireline_Pressure_Data_Table
		  ADD WellDeviation float 
			, PretestRate1 float 
			, PretestVol1 float 
			, PretestDuration1 float 
			, PretestRate2 float 
			, PretestVol2 float 
			, PretestDuration2 float 
			, AnnualPressureBefore float 
			, AnnualPressureAfter float 
			, InitialDrawDownPressure float  
			, RepeatDrawDownPressure1 float  
			, RepeatDrawDownPressure2 float  
			, TotalTestTime float  
			, TimeSinceDrilled float 
			, MudWeight float 
			, FinalTemperature float 
			, SixSecSlope float 
			, ProbeOrientation float 
			, CirculationRate float 
			, PumpStatus float  
			, TestType nvarchar(50)  
			, QualityBitBestTest nvarchar(50)  
			, NumberBestTest float  
			, TestTypeRemark nvarchar(100) 
			, ResultRemark nvarchar(150) 
			, InitialFormationEMW float 
			, RepeatFormationEMW1 float 
			, RepeatFormationEMW2 float 
			, RepeateFormationPressure1 float 
			, RepeateFormationPressure2 float  
	end 

	if @@error <> 0
	begin
		rollback tran
		return
	end

	if not exists (select TableName from tbl_Unit_Conversions where TableName = 'Wireline_Pressure_Data_Table' and FieldName = 'WellDeviation')
	begin
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'WellDeviation',	983,	1639,	1639,	1639,	1639,	165,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestRate1',	542,	1664,	1665,	1664,	1664,	82,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestVol1',	1483,	1499,	1500,	1499,	1499,	242,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestDuration1',	1390,	1390,	1390,	1390,	1390,	229,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestRate2',	542,	1664,	1665,	1664,	1664,	82,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestVol2',	1483,	1499,	1500,	1499,	1499,	242,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'PretestDuration2',	1390,	1390,	1390,	1390,	1390,	229,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'AnnualPressureBefore',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'AnnualPressureAfter',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'InitialDrawDownPressure',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeatDrawDownPressure1',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeatDrawDownPressure2',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'TotalTestTime',	1390,	1390,	1390,	1390,	1390,	229,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'TimeSinceDrilled',	1390,	1396,	1396,	1396,	1396,	229,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'MudWeight',	309,	1634,	310,	310,	310,	48,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'FinalTemperature',	1364,	1640,	1641,	1641,	1641,	225,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'SixSecSlope',	1069,	1069,	1069,	1069,	1069,	174,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'ProbeOrientation',	983,	1639,	1639,	1639,	1639,	165,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'CirculationRate',	542,	545,	552,	552,	552,	82,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'InitialFormationEMW',	1024,	1659,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeatFormationEMW1',	1024,	1659,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeatFormationEMW2',	1024,	1659,	1026, 1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeateFormationPressure1',	1024,	1028,	1026,	1026,	1026,	169,	0)
	
		insert into tbl_Unit_Conversions
		(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		values
		('Wireline_Pressure_Data_Table',	'RepeateFormationPressure2',	1024,	1028,	1026,	1026,	1026,	169,	0)
	end
	
	--ini apa bisa di publisher??
	update tbl_Unit_Conversions set InternalUnits_Id=1483, MetricUnits_Id=1491, ImperialUnits_Id=1493, API_Units_Id=1493, CustomUnits_Id=1491
	where TableName='Wireline_Pressure_Data_Table' and  FieldName='Volume_Pumped'
	

	Alter Table Wireline_Pressure_Data_Table
	drop constraint Wireline_Run_Table_Wireline_Pressure_Data_Table_FK1
	
	Alter Table WLPView
	drop constraint FK_WLPView_Wireline_Run_Table
	--
end



-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================
GO




