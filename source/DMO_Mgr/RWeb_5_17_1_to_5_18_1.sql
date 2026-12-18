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
		and DBVer_Minor = 17 
		and ( DBVer_Build = 1)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select name from sysobjects where name = 'LU_LWDClass')
begin
	CREATE TABLE [dbo].[LU_LWDClass]
	(
		[LWDClassId] [uniqueidentifier] NOT NULL,
		[LWDClassDescription] [nvarchar](50) NULL
		CONSTRAINT [PK_LU_LWDClass] PRIMARY KEY CLUSTERED 
		(
			[LWDClassId] ASC
		)
		ON [PRIMARY]
	) ON [PRIMARY]
		
	ALTER TABLE [dbo].[LU_LWDClass] ADD  CONSTRAINT [DF_LU_LWDClass_LWDClassId]  DEFAULT (newid()) FOR [LWDClassId]
end

if not exists (select name from sysobjects where name = 'LU_LWDSubClass')
begin
	CREATE TABLE [dbo].[LU_LWDSubClass]
	(
		[LWDSubClassId] [uniqueidentifier] NOT NULL,
		[LWDClassId] [uniqueidentifier] NULL,
		[LWDSubClassDescription] [nvarchar](50) NULL
		CONSTRAINT [PK_LU_LWDSubClass] PRIMARY KEY CLUSTERED 
		(
			[LWDSubClassId] ASC
		)
		ON [PRIMARY]
	) ON [PRIMARY]

	ALTER TABLE [dbo].[LU_LWDSubClass]  WITH CHECK ADD  CONSTRAINT [FK_LU_LWDSubClass_LU_LWDClass] FOREIGN KEY([LWDClassId])
	REFERENCES [dbo].[LU_LWDClass] ([LWDClassId])
	
	ALTER TABLE [dbo].[LU_LWDSubClass] CHECK CONSTRAINT [FK_LU_LWDSubClass_LU_LWDClass]
end


if not exists (select LWDClassId from LU_LWDClass where LWDClassId = 'CC55A390-AF16-4E91-BB5F-A6186558E601') 
begin
	--Inset Data LU_LWDClass dan LU_LWDSubClass
	insert into LU_LWDClass 
	select 'CC55A390-AF16-4E91-BB5F-A6186558E601', 'Gamma Ray'

	insert into LU_LWDSubClass 
	select newid(), 'CC55A390-AF16-4E91-BB5F-A6186558E601', 'Standard'
	insert into LU_LWDSubClass 
	select newid(), 'CC55A390-AF16-4E91-BB5F-A6186558E601', 'Near-bit Gamma Ray'

	insert into LU_LWDClass
	select '01E66EB5-F82E-495D-AE39-A0E0C6988A79', 'Acoustic'

	insert into LU_LWDSubClass 
	select newid(), '01E66EB5-F82E-495D-AE39-A0E0C6988A79', 'Monopole'
	insert into LU_LWDSubClass 
	select newid(), '01E66EB5-F82E-495D-AE39-A0E0C6988A79', 'Quadrupole'

	insert into LU_LWDClass
	select 'CE4E2F56-7602-4824-90FD-AF140E98FC37', 'Combo'

	insert into LU_LWDSubClass 
	select newid(), 'CE4E2F56-7602-4824-90FD-AF140E98FC37', 'Gamma Ray Resistivity'
	insert into LU_LWDSubClass 
	select newid(), 'CE4E2F56-7602-4824-90FD-AF140E98FC37', 'Density Neutron'
	insert into LU_LWDSubClass 
	select newid(), 'CE4E2F56-7602-4824-90FD-AF140E98FC37', 'Gamma Ray Resistivity/Density Neutron'

	insert into LU_LWDClass
	select '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Resistivity'

	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Electro-magnetic propogation'
	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Laterolog'
	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Bit Resistivity'
	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'High-Res Resistivity Image'
	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Azimuthal Deep'
	insert into LU_LWDSubClass 
	select newid(), '61EFFD15-54A9-4916-93EF-39FB0AAFB145', 'Azimuthal Ultra Deep'

	insert into LU_LWDClass
	select '36A1C30E-61BE-474E-9CB2-8394EB89DCE6', 'HPHT'
	insert into LU_LWDClass
	select 'CE6F8003-4EA3-47F0-99EF-AF8E4485F1BC', 'MWD'
	insert into LU_LWDClass
	select 'F606BD80-7413-4CE3-ADBE-32EA5CFE15A0', 'Checkout While Drilling'
	insert into LU_LWDClass
	select '726EACF7-8009-4B8F-8097-714F4AFD54B6', 'Density'
	insert into LU_LWDClass
	select '7B192EDE-7B02-4053-8AD8-2E4433D9C181', 'Nuclear Magnetic Resonance'
	insert into LU_LWDClass
	select 'EB9C2FE3-BDEF-4639-AB26-5EEDE2B30F95', 'Neutron'
	insert into LU_LWDClass
	select 'E68F8F6B-6770-426A-BAE4-C49F632077D8', 'Fluid Sampling While Drilling'
	insert into LU_LWDClass
	select 'D92F480D-A160-428B-A886-7950221D3D58', 'Formation Pressure'	
end 



if not exists (select name from sysobjects where name = 'LU_WirelineClass')
begin
	CREATE TABLE [dbo].[LU_WirelineClass]
	(
		[WirelineClassId] [uniqueidentifier] NOT NULL,
		[WirelineClassDescription] [nvarchar](50) NULL
		CONSTRAINT [PK_LU_WirelineClass] PRIMARY KEY CLUSTERED 
		(
			[WirelineClassId] ASC
		)
		ON [PRIMARY]
	) ON [PRIMARY]
		
	ALTER TABLE [dbo].[LU_WirelineClass] ADD  CONSTRAINT [DF_LU_WirelineClass_WirelineClassId]  DEFAULT (newid()) FOR [WirelineClassId]
end

if not exists (select name from sysobjects where name = 'LU_WirelineSubClass')
begin
	CREATE TABLE [dbo].[LU_WirelineSubClass]
	(
		[WirelineSubClassId] [uniqueidentifier] NOT NULL,
		[WirelineClassId] [uniqueidentifier] NULL,
		[WirelineSubClassDescription] [nvarchar](50) NULL
		CONSTRAINT [PK_LU_WirelineSubClass] PRIMARY KEY CLUSTERED 
		(
			[WirelineSubClassId] ASC
		)
		ON [PRIMARY]
	) ON [PRIMARY]


	ALTER TABLE [dbo].[LU_WirelineSubClass]  WITH CHECK ADD  CONSTRAINT [FK_LU_WirelineSubClass_LU_WirelineClass] FOREIGN KEY([WirelineClassId])
	REFERENCES [dbo].[LU_WirelineClass] ([WirelineClassId])

	ALTER TABLE [dbo].[LU_WirelineSubClass] CHECK CONSTRAINT [FK_LU_WirelineSubClass_LU_WirelineClass]
end

if not exists (select wirelineClassId from LU_WirelineClass where wirelineClassId = 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710') 
begin
	insert into LU_WirelineClass
	select 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Borehole Seismic'

	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Unspecified VSP'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Checkshot'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Zero-Offset VSP'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Walk-Away VSP'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Walk-Above VSP'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Walk-Around VSP'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Salt Proximity'
	insert into LU_WirelineSubClass 
	select newid(), 'FA9A8DBC-766D-4B5D-B7DA-0CF799F61710', 'Crosswell'

	insert into LU_WirelineClass
	select 'BF59C2F1-2575-4472-8865-0FC950F262E8', 'Gamma Ray'

	insert into LU_WirelineSubClass 
	select newid(), 'BF59C2F1-2575-4472-8865-0FC950F262E8', 'Standard'
	insert into LU_WirelineSubClass 
	select newid(), 'BF59C2F1-2575-4472-8865-0FC950F262E8', 'Spectral'

	insert into LU_WirelineClass
	select '2D741759-79AE-4E03-BBC5-3BA519629E9D', 'Image Log'

	insert into LU_WirelineSubClass 
	select newid(), '2D741759-79AE-4E03-BBC5-3BA519629E9D', 'Resistivity Water-Based Mud'
	insert into LU_WirelineSubClass 
	select newid(), '2D741759-79AE-4E03-BBC5-3BA519629E9D', 'Resistivity Oil-Based Mud'
	insert into LU_WirelineSubClass 
	select newid(), '2D741759-79AE-4E03-BBC5-3BA519629E9D', 'Image Log Other'
	insert into LU_WirelineSubClass 
	select newid(), '2D741759-79AE-4E03-BBC5-3BA519629E9D', 'Acoustic'

	insert into LU_WirelineClass
	select '7B45C296-113D-4012-BBDC-4155E1E12876', 'Resistivity'

	insert into LU_WirelineSubClass 
	select newid(), '7B45C296-113D-4012-BBDC-4155E1E12876', 'Laterolog'
	insert into LU_WirelineSubClass 
	select newid(), '7B45C296-113D-4012-BBDC-4155E1E12876', 'Induction'
	insert into LU_WirelineSubClass 
	select newid(), '7B45C296-113D-4012-BBDC-4155E1E12876', 'Tri-axial Resistivity'
	insert into LU_WirelineSubClass 
	select newid(), '7B45C296-113D-4012-BBDC-4155E1E12876', 'Micro Resistivity'

	insert into LU_WirelineClass
	select '5D7EE2BB-BAB7-432D-88FB-42EA8B338BD6', 'Neutron'

	insert into LU_WirelineSubClass 
	select newid(), '5D7EE2BB-BAB7-432D-88FB-42EA8B338BD6', 'Sourceless'
	insert into LU_WirelineSubClass 
	select newid(), '5D7EE2BB-BAB7-432D-88FB-42EA8B338BD6', 'Pulsed Neutron'
	insert into LU_WirelineSubClass 
	select newid(), '5D7EE2BB-BAB7-432D-88FB-42EA8B338BD6', 'Standard'

	insert into LU_WirelineClass
	select '14B9356F-0D0E-43FF-939D-5BC02638AD23', 'Combo'

	insert into LU_WirelineSubClass 
	select newid(), '14B9356F-0D0E-43FF-939D-5BC02638AD23', 'Gamma Ray Resistivity'
	insert into LU_WirelineSubClass 
	select newid(), '14B9356F-0D0E-43FF-939D-5BC02638AD23', 'Gamma Ray Resistivity, Density, Neutron'
	insert into LU_WirelineSubClass 
	select newid(), '14B9356F-0D0E-43FF-939D-5BC02638AD23', 'Gamma Ray Resistivity, Density, Neutron, Acoustic'

	insert into LU_WirelineClass
	select 'F540BF57-A7CA-4AD4-B479-634987AE45A6', 'Caliper'

	insert into LU_WirelineSubClass 
	select newid(), 'F540BF57-A7CA-4AD4-B479-634987AE45A6', 'Standard'
	insert into LU_WirelineSubClass 
	select newid(), 'F540BF57-A7CA-4AD4-B479-634987AE45A6', 'Multi-Arm'

	insert into LU_WirelineClass
	select '202F3E8A-7BAB-4D57-A6F8-7990BFD58B2C', 'Spontaneous Potential'

	insert into LU_WirelineSubClass 
	select newid(), '202F3E8A-7BAB-4D57-A6F8-7990BFD58B2C', 'Standard'

	insert into LU_WirelineClass
	select '0D97577D-DEEA-426A-9821-8C434A255074', 'Density'

	insert into LU_WirelineSubClass 
	select newid(), '0D97577D-DEEA-426A-9821-8C434A255074', 'Standard'

	insert into LU_WirelineClass
	select '5FE77136-565B-4E07-9A7E-8FCAFA00DEBE', 'Acoustic'

	insert into LU_WirelineSubClass 
	select newid(), '5FE77136-565B-4E07-9A7E-8FCAFA00DEBE', 'Monopole Only'
	insert into LU_WirelineSubClass 
	select newid(), '5FE77136-565B-4E07-9A7E-8FCAFA00DEBE', 'Cross-Dipole'

	insert into LU_WirelineClass
	select 'B2FD6FB2-925C-4041-8FD1-96FB4CE3662F', 'Nuclear Magnetic Resonance'

	insert into LU_WirelineSubClass 
	select newid(), 'B2FD6FB2-925C-4041-8FD1-96FB4CE3662F', 'Standard'

	insert into LU_WirelineClass
	select '645371F1-C0D9-4658-BC47-9DF1B45FA56D', 'Sidewall Core'

	insert into LU_WirelineSubClass 
	select newid(), '645371F1-C0D9-4658-BC47-9DF1B45FA56D', 'Percussion'
	insert into LU_WirelineSubClass 
	select newid(), '645371F1-C0D9-4658-BC47-9DF1B45FA56D', 'Rotary'

	insert into LU_WirelineClass
	select '3F31F8E0-54BF-4C8D-93C5-C19DF93A48A7', 'Interval Formation Tester'
	insert into LU_WirelineClass
	select '10359412-565D-4CBD-8FF4-C1F1DB086381', 'Formation Pressure'
	insert into LU_WirelineClass
	select '1E8F733E-94C6-4E83-BDCF-CFB778A83029', 'Dielectric'
	insert into LU_WirelineClass
	select '649F403C-B1A5-417F-9837-D12276F26775', 'Spectroscopy'
	insert into LU_WirelineClass
	select '96A4E517-8BCD-4166-92CF-D4728C5B663B', 'Fluid Samples'
end



if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'LWD_TOOLS' and C.name = 'LWDClassId')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'LWD_TOOLS', 'LWDClassId', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_TOOLS', 'LWDSubClassId', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'LWD_TOOLS', 'ToolDescription', 'nvarchar(75) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE LWD_TOOLS
		  ADD LWDClassId uniqueidentifier 
			, LWDSubClassId uniqueidentifier 
			, ToolDescription nvarchar(75) 
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Wireline_Run_Table' and C.name = 'WirelineRunClassId')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Wireline_Run_Table', 'WirelineRunClassId', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Run_Table', 'WirelineRunSubClassId', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Wireline_Run_Table
		  ADD WirelineRunClassId uniqueidentifier 
			, WirelineRunSubClassId uniqueidentifier 
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'LWD_TIME_DATA' and C.name = 'TotInvisibleLostTime')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'LWD_TIME_DATA', 'TotInvisibleLostTime', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE LWD_TIME_DATA
		  ADD TotInvisibleLostTime float 
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
	
	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('LWD_TIME_DATA',	'TotInvisibleLostTime',	1390,	1396,	1396,	1396,	1396,	229,	0)
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'LWD_OPS' and C.name = 'Invisible')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'LWD_OPS', 'Invisible', 'bit null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE LWD_OPS
		  ADD Invisible bit
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Wireline_Header_Table' and C.name = 'WirelineClassId')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Wireline_Header_Table', 'WirelineClassId', 'uniqueidentifier null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Wireline_Header_Table', 'WirelineSubClassId', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Wireline_Header_Table
		  ADD WirelineClassId uniqueidentifier
			, WirelineSubClassId uniqueidentifier
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'MUD_DATA' and C.name = 'MudWeightMin')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'MUD_DATA', 'MudWeightMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'MudWeightMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'FViscosityMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'FViscosityMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'PViscosityMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'PViscosityMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'LCMMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'LCMMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'YieldPointMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'YieldPointMax', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'MUD_DATA', 'FL_APIMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'FL_APIMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'FL_HPHTMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'FL_HPHTMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Corr_Solids_pcMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Corr_Solids_pcMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'HGS_pcMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'HGS_pcMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'PHMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'PHMax', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'MUD_DATA', 'ChloridesMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'ChloridesMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'KCL_pcMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'KCL_pcMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Oil_pcMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Oil_pcMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Water_pcMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'Water_pcMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'CaCl2_Water', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'CaCl2_WaterMin', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'MUD_DATA', 'CaCl2_WaterMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'ElectricalStabilityMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'ElectricalStabilityMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'WaterPhaseSalMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'WaterPhaseSalMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'EsterWaterRatioMin', 'nvarchar(15) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'EsterWaterRatioMax', 'nvarchar(15) null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'CaCl2Min', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'CaCl2Max', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'HotMudWeightMin', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'MUD_DATA', 'HotMudWeightMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'AlkalinityMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'AlkalinityMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'LimeMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'LimeMax', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'NaClMin', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'MUD_DATA', 'NaClMax', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE MUD_DATA
		  ADD MudWeightMin float
			, MudWeightMax float
			, FViscosityMin float
			, FViscosityMax float
			, PViscosityMin float
			, PViscosityMax float
			, LCMMin float
			, LCMMax float
			, YieldPointMin float
			, YieldPointMax float
			, FL_APIMin float
			, FL_APIMax float
			, FL_HPHTMin float
			, FL_HPHTMax float
			, Corr_Solids_pcMin float
			, Corr_Solids_pcMax float
			, HGS_pcMin float
			, HGS_pcMax float
			, PHMin float
			, PHMax float
			, ChloridesMin float
			, ChloridesMax float
			, KCL_pcMin float
			, KCL_pcMax float
			, Oil_pcMin float
			, Oil_pcMax float
			, Water_pcMin float
			, Water_pcMax float
			, CaCl2_Water float
			, CaCl2_WaterMin float
			, CaCl2_WaterMax float
			, ElectricalStabilityMin float
			, ElectricalStabilityMax float
			, WaterPhaseSalMin float
			, WaterPhaseSalMax float
			, EsterWaterRatioMin nvarchar(15)
			, EsterWaterRatioMax nvarchar(15)
			, CaCl2Min float
			, CaCl2Max float
			, HotMudWeightMin float
			, HotMudWeightMax float
			, AlkalinityMin float
			, AlkalinityMax float
			, LimeMin float
			, LimeMax float
			, NaClMin float
			, NaClMax float 
	
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
	
	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'MudWeightMin',	309,	1634,	310,	310,	310,	48,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'MudWeightMax',	309,	1634,	310,	310,	310,	48,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'FViscosityMin',	542,	1649,	1648,	1648,	1648,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'FViscosityMax',	542,	1649,	1648,	1648,	1648,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'PViscosityMin',	1462,	1468,	1468,	1468,	1468,	240,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'PViscosityMax',	1462,	1468,	1468,	1468,	1468,	240,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'LCMMin',	177,	177,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'LCMMax',	177,	177,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'YieldPointMin',	1333,	1333,	1646,	1646,	1646,	220,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'YieldPointMax',	1333,	1333,	1646,	1646,	1646,	220,	0)


	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'FL_APIMin',	542,	1642,	1642,	1642,	1642,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'FL_APIMax',	542,	1642,	1642,	1642,	1642,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Fl_HPHTMin',	542,	1642,	1642,	1642,	1642,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Fl_HPHTMax',	542,	1642,	1642,	1642,	1642,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Corr_Solids_pcMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Corr_Solids_pcMax',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'HGS_pcMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'HGS_pcMax',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'PHMin',	NULL,	NULL,	NULL,	NULL,	NULL,	0,	1)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'PHMax',	NULL,	NULL,	NULL,	NULL,	NULL,	0,	1)


	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'ChloridesMin',	177,	1643,	1643,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'ChloridesMax',	177,	1643,	1643,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'KCL_pcMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'KCL_pcMax',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Oil_pcMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Oil_pcMax',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Water_pcMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'Water_pcMax',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'CaCl2_Water',	177,	1643,	1644,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'CaCl2_WaterMin',	177,	1643,	1644,	1643,	1643,	29,	0)


	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'CaCl2_WaterMax',	177,	1643,	1644,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'ElectricalStabilityMin',	390,	390,	390,	390,	390,	64,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'ElectricalStabilityMax',	390,	390,	390,	390,	390,	64,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'WaterPhaseSalMin',	177,	1643,	1643,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'WaterPhaseSalMax',	177,	1643,	1643,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'EsterWaterRatioMin',	NULL,	NULL,	NULL,	NULL,	NULL,	0,	1)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'EsterWaterRatioMax',	NULL,	NULL,	NULL,	NULL,	NULL,	0,	1)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'CaCl2Min',	177,	1643,	1644,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'CaCl2Max',	177,	1643,	1644,	1643,	1643,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'HotMudWeightMin',	309,	1634,	310,	310,	310,	48,	0)


	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'HotMudWeightMax',	309,	1634,	310,	310,	310,	48,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'AlkalinityMin',	1483,	1501,	1500,	1499,	1501,	242,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'AlkalinityMax',	1483,	1501,	1500,	1499,	1501,	242,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'LimeMin',	177,	1643,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'LimeMax',	177,	1643,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'NaClMin',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('MUD_DATA',	'NaClMax',	170,	170,	170,	170,	170,	28,	0)
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Morning_Report_Table' and C.name = 'Fluid_Loss_API')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Morning_Report_Table', 'Fluid_Loss_API', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'LCM', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Alkalinity', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Lime', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'NaCl', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rmf', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rmf_Temp', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rm', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rm_Temp', 'float null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rmc', 'float null', 'all', null, 0, 0
		
		exec sp_repladdcolumn 'Morning_Report_Table', 'Rmc_Temp', 'float null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Morning_Report_Table
		  ADD Fluid_Loss_API float
			, LCM float
			, Alkalinity float
			, Lime float
			, NaCl float
			, Rmf float
			, Rmf_Temp float
			, Rm float
			, Rm_Temp float
			, Rmc float
			, Rmc_Temp float
	
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end
	
	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Fluid_Loss_API',	542,	1642,	1642,	1645,	1642,	82,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'LCM',	177,	177,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Alkalinity',	1483,	1501,	1500,	1499,	1501,	242, 0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Lime',	177,	1643,	1644,	1644,	1644,	29,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'NaCl',	170,	170,	170,	170,	170,	28,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rmf',	394,	394,	394,	394,	394,	65,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rmf_Temp',	1364,	1640,	1641,	1641,	1641,	225,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rm',	394,	394,	394,	394,	394,	65,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rm_Temp',	1364,	1640,	1641,	1641,	1641,	225,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rmc',	394,	394,	394,	394,	394,	65,	0)

	INSERT INTO tbl_Unit_Conversions 
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	VALUES
	('Morning_Report_Table',	'Rmc_Temp',	1364,	1640,	1641,	1641,	1641,	225,	0)
	
end

--Add Biostratigraphy Table
if not exists (select name from sysobjects where name = 'MR_Biostratigraphy_Table')
begin
	CREATE TABLE [dbo].[MR_Biostratigraphy_Table](
		[MRBAuto] [uniqueidentifier] NOT NULL,
		[MRAuto] [uniqueidentifier] NOT NULL,
		[Report_Date] [datetime] NULL,
		[Seq] [int] NULL,
		[Top_Depth] [float] NULL,
		[Bottom_Depth] [float] NULL,
		[Biostrat_Zone] [nvarchar](75) NULL,
		[Age] [nvarchar](50) NULL,
		[Litho_Stratigraphy_Id] [uniqueidentifier] NULL,
		[Comments] [nvarchar](150) NULL,
	 CONSTRAINT [MR_Biostratigraphy_Table_PK] PRIMARY KEY NONCLUSTERED 
	(
		[MRBAuto] ASC
	) ON [PRIMARY]
	) ON [PRIMARY]


	ALTER TABLE [dbo].[MR_Biostratigraphy_Table]  WITH NOCHECK ADD  CONSTRAINT [MR_Biostratigraphy_Table_FK00] FOREIGN KEY([MRAuto])
	REFERENCES [dbo].[Morning_Report_Table] ([MRAuto])
	NOT FOR REPLICATION 

	ALTER TABLE [dbo].[MR_Biostratigraphy_Table] CHECK CONSTRAINT [MR_Biostratigraphy_Table_FK00]

	ALTER TABLE [dbo].[MR_Biostratigraphy_Table] ADD  CONSTRAINT [DF_MR_Biostratigraphy_Table_MRBAuto]  DEFAULT (newid()) FOR [MRBAuto]

	insert into tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	values
	('MR_Biostratigraphy_Table',	'Bottom_Depth',	698,	698,	709,	709,	698,	105,	0)

	insert into tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	values
	('MR_Biostratigraphy_Table',	'Seq',	NULL,	NULL,	NULL,	NULL,	NULL,	0,	1)

	insert into tbl_Unit_Conversions
	(TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
	values
	('MR_Biostratigraphy_Table',	'Top_Depth',	698,	698,	709,	709,	698,	105,	0)
end



if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Morning_Report_Table' and C.name = 'Biostratigraphy')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Morning_Report_Table', 'Biostratigraphy', 'ntext null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Morning_Report_Table
		  ADD Biostratigraphy ntext 
	end 
	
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




