
	DECLARE @ToolId as uniqueidentifier
	DECLARE @LUToolId as uniqueidentifier
	DECLARE @LUDescription as nvarchar(50)
	DECLARE POS_CURSOR CURSOR FOR
	SELECT A.Tool_ID, A.LU_Tool_ID 
	FROM (LWD_TOOLS A  
		Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on A.Tool_ID = L.LLSourceId) 
	ORDER BY Tool_ID ASC 
	OPEN POS_CURSOR
	FETCH FROM POS_CURSOR INTO @ToolId, @LUToolId
	WHILE @@FETCH_STATUS = 0
	BEGIN	
		SELECT @LUDescription = M.ToolMnemonic + ' (' + S.ToolSpec_Desc + ')' FROM (LU_LWD_Tool_Specs S INNER JOIN LU_LWD_TOOL_MNEMONICS M ON S.ToolMnemonic_Id = M.ToolMnemonic_Id) where S.ToolSpec_ID = @LUToolId ORDER BY M.ToolMnemonic + ' (' + S.ToolSpec_Desc + ')' 
		UPDATE LWD_TOOLS SET ToolDescription = @LUDescription WHERE Tool_ID = @ToolId

		FETCH NEXT FROM POS_CURSOR INTO @ToolId, @LUToolId
	END
	CLOSE POS_CURSOR
	DEALLOCATE POS_CURSOR

	-----------------------------------------------------------------------------------------------------------------------------

	ALTER TABLE dbo.LWD_TOOLS
	ALTER COLUMN LU_Tool_ID UNIQUEIDENTIFIER NULL

	-----------------------------------------------------------------------------------------------------------------------------

	Create Table #MorningTemp
	(
		ID INT IDENTITY(1,1),
		mrauto uniqueidentifier,
		bflag bit,	
		ffluidloss float
		
		PRIMARY KEY 
		(
			ID 
		) 
	)

	insert into #MorningTemp 
	select MRAuto, HTHP_Flag, Fluid_Loss from morning_report_table
			
	DECLARE @idLoop as int
	DECLARE @mrautoLoop as uniqueidentifier
	DECLARE @flagLoop as bit
	DECLARE @fluidlossLoop as float
	DECLARE POS_CURSOR CURSOR FOR
	SELECT ID, mrauto, bflag, ffluidloss FROM #MorningTemp ORDER BY ID ASC 
	OPEN POS_CURSOR
	FETCH FROM POS_CURSOR INTO @idLoop, @mrautoLoop, @flagLoop, @fluidlossLoop
	WHILE @@FETCH_STATUS = 0
	BEGIN
		if @flagLoop = 0
		BEGIN
			Update morning_report_table set Fluid_Loss_API = @fluidlossLoop, Fluid_Loss = null  where MRAuto = @mrautoLoop
		END 

		FETCH NEXT FROM POS_CURSOR INTO @idLoop, @mrautoLoop, @flagLoop, @fluidlossLoop
	END
	CLOSE POS_CURSOR
	DEALLOCATE POS_CURSOR	

	DROP TABLE #MorningTemp

	-----------------------------------------------------------------------------------------------------------------------------

	UPDATE Morning_Report_Table SET ester_water_ratio = REPLACE(ester_water_ratio, '/', ':')

	-----------------------------------------------------------------------------------------------------------------------------




	----REX UPDATE-----------------------------------------------------------------------------------------------------------------
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'320582E7-88C5-4A8F-84D0-EE3755F3441F', 0, 	'TotInvisibleLostTime',	'LWD Tot Invisible Lost Time',	NULL,	5,	229,	0,	   '',                 	'LWD Data/Header Data/Time Summary',	getdate(),	getdate())





	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'MudWeightMin',	'Mud Weight Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'MudWeightMax',	'Mud Weight Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FViscosityMin',	'FViscosity Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FViscosityMax',	'FViscosity Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'PViscosityMin',	'PViscosity Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'PViscosityMax',	'PViscosity Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'LCMMin',	'LCM Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'LCMMax',	'LCM Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'YieldPointMin',	'Yield Point Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'YieldPointMax',	'Yield Point Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FL_APIMin',	'FL API Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FL_APIMax',	'FL API Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FL_HPHTMin',	'FL HPHT Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'FL_HPHTMax',	'FL HPHT Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Corr_Solids_pcMin',	'Corr Solids pc Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Corr_Solids_pcMax',	'Corr Solids pc Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'HGS_pcMin',	'HGS pc Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'HGS_pcMax',	'HGS pc Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'PHMin',	'PH Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'PHMax',	'PH Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'ChloridesMin',	'Chlorides Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'ChloridesMax',	'Chlorides Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'KCL_pcMin',	'KCL pc Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'KCL_pcMax',	'KCL pc Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Oil_pcMin',	'Oil pc Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Oil_pcMax',	'Oil pc Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Water_pcMin',	'Water pc Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'Water_pcMax',	'Water pc Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'CaCl2_Water',	'CaCl2 Water',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'CaCl2_WaterMin',	'CaCl2 Water Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'CaCl2_WaterMax',	'CaCl2 Water Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'ElectricalStabilityMin',	'Electrical Stability Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'ElectricalStabilityMax',	'Electrical Stability Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'WaterPhaseSalMin',	'WaterPhaseSal Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'WaterPhaseSalMax',	'WaterPhaseSal Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'EsterWaterRatioMin',	'Ester Water Ratio Min',	NULL,	1,	0,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'EsterWaterRatioMax',	'Ester Water Ratio Max',	NULL,	1,	0,	0,	'',                    	'LWD Data/Mud Data/OBM',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'CaCl2Min',	'CaCl2 Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'CaCl2Max',	'CaCl2 Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'HotMudWeightMin',	'Hot Mud Weight Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'HotMudWeightMax',	'Hot Mud Weight Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'AlkalinityMin',	'Alkalinity Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'AlkalinityMax',	'Alkalinity Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Properties',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'LimeMin',	'Lime Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'LimeMax',	'Lime Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'NaClMin',	'NaCl Min',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'A451664F-5C19-4D2C-B4F1-7E5032916F53',	0,	'NaClMax',	'NaCl Max',	NULL,	5,	48,	0,	'',                    	'LWD Data/Mud Data/Details',	getdate(), getdate())




	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Fluid_Loss_API',	'Fluid Loss API',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'LCM',	'LCM',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Alkalinity',	'Alkalinity',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Lime',	'Lime',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'NaCl',	'NaCl',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rmf',	'Rmf',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rmf_Temp',	'Rmf Temp',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rm',	'Rm',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rm_Temp',	'Rm Temp',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	
	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	( newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rmc',	'Rmc',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	(newid(),	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Rmc_Temp',	'Rmc Temp',	NULL,	5,	48,	0,	'',                    	'Morning Reports/Mud Data', getdate(), getdate())	




	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('530A65A0-50FF-4BA4-AB48-F3EC46CBC805',	'LU_LWDClass',	'LU_LWDClass',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('E2B3CF68-AB8E-4323-808F-89FE46DF3362',	'LU_LWDSubClass',	'LU_LWDSubClass',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('41D6DAE1-45BD-4D2E-BB7A-6939C4559FC8',	'LU_WirelineClass',	'LU_WirelineClass',	NULL,	'',	'',	getdate(), getdate() )

	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('9C22DE9D-F898-408B-9B74-6A4E7F4A66C8',	'LU_WirelineSubClass',	'LU_WirelineSubClass',	NULL,	'',	'',	getdate(), getdate() )




	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('16554240-D062-4F88-8645-B73A4714FCCA',	'530A65A0-50FF-4BA4-AB48-F3EC46CBC805',	0,	'LWDClassDescription',	'LWDClassDescription',	NULL,	1,	0,	0,	'', 'LWD Data/Tool Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('6D8BA667-9481-4A21-A59A-EE643B546A90',	'530A65A0-50FF-4BA4-AB48-F3EC46CBC805',	0,	'LWDClassId',	'LWDClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('A590F498-DFF4-4338-906A-CF2ED137071D',	'E2B3CF68-AB8E-4323-808F-89FE46DF3362',	0,	'LWDSubClassDescription',	'LWDSubClassDescription',	NULL,	1,	0,	0,	'', 'LWD Data/Tool Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('AF796456-0CDF-42B9-A88B-1BA82C420B16',	'E2B3CF68-AB8E-4323-808F-89FE46DF3362',	0,	'LWDSubClassId',	'LWDSubClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('83BCFE9B-A19B-40C3-8887-3CC2DAB88A84',	'41D6DAE1-45BD-4D2E-BB7A-6939C4559FC8',	0,	'WirelineClassDescription',	'WirelineClassDescription',	NULL,	1,	0,	0,	'', 'Wireline Data/Run Data',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('50D6738D-1807-4D08-824F-4A36F17B720E',	'41D6DAE1-45BD-4D2E-BB7A-6939C4559FC8',	0,	'WirelineClassId',	'WirelineClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())




	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('5599587C-C251-4BFC-BEB9-B9D5CF0F98FC',	'9C22DE9D-F898-408B-9B74-6A4E7F4A66C8',	0,	'WirelineSubClassDescription',	'WirelineSubClassDescription',	NULL,	1,	0,	0,	'', 'Wireline Data/Run Data',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('0687E6E9-C640-4A0F-A862-E4171EDB0D15',	'9C22DE9D-F898-408B-9B74-6A4E7F4A66C8',	0,	'WirelineSubClassId',	'WirelineSubClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('EF392B8E-47EC-43F3-A4EC-7EA4CF0964BC',	'0AB18FCC-5B35-476C-A645-4D4F19433230',	0,	'LWDClassId',	'LWDClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('B50EE33B-76E5-4918-A19C-137E11B0960C',	'0AB18FCC-5B35-476C-A645-4D4F19433230',	0,	'LWDSubClassId',	'LWDSubClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('979E42E4-B759-43EF-9C40-70D9F551E299',	'C7F70AE7-BF77-4A96-ACA0-619428C49D0F',	0,	'WirelineRunClassId',	'WirelineRunClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('AEF51905-83B5-4BE5-9D54-65AA181E00B9',	'C7F70AE7-BF77-4A96-ACA0-619428C49D0F',	0,	'WirelineRunSubClassId',	'WirelineRunSubClassId',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())




	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('8C56068B-DDA3-4056-902D-733D25EA986E',	1,	'6D8BA667-9481-4A21-A59A-EE643B546A90',	'EF392B8E-47EC-43F3-A4EC-7EA4CF0964BC',	NULL)


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('7EB695D3-0BFE-44BC-85A3-BC03EDEAA4D2',	1,	'AF796456-0CDF-42B9-A88B-1BA82C420B16',	'B50EE33B-76E5-4918-A19C-137E11B0960C',	NULL)	


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('8B12B855-FDC8-42BD-9CB6-2450650B6BDA',	1,	'50D6738D-1807-4D08-824F-4A36F17B720E',	'979E42E4-B759-43EF-9C40-70D9F551E299',	NULL)	


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('AE7A81DF-1FCE-430D-BA2F-C5429BDA92D3',	1,	'0687E6E9-C640-4A0F-A862-E4171EDB0D15',	'AEF51905-83B5-4BE5-9D54-65AA181E00B9',	NULL)	



	update  QUERY_TEMPLATES set XML_FILE = '<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>LWD_HEADER</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_TOOLS</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_DATA_ACQUISITION</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_LWD</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>MUD_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>BitRunData_From_LWDHeader</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_HOLE_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_TIME_DATA</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_TOOL_SPECS</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_TOOL_MNEMONICS</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_TOOL_MEASTYPES</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_DATAQUALITY</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LWD_TELEMETRY</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWD_TELEMETRYTYPES</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWDClass</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_LWDSubClass</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL></ROOT>' where Qry_TemplateID = 'B394A6D8-0645-4878-9A53-BBB035CD7850'
	update  QUERY_TEMPLATES set XML_FILE = '<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Header_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Run_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Ops_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Event_Codes</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Wireline_Log_Codes</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Wireline</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Wireline</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Wireline</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_WirelineClass</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_WirelineSubClass</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/></ROOT>' where Qry_TemplateID = '966B80EE-3FE0-41DE-B979-F109AF19394D'



	insert into QUERY_TEMPLATES
	(QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	values
	('12E03983-3F71-4073-8203-B8907B3B2929',	'74467B74-1193-48A4-AA76-2B6477A175E6',	'Morning Report Biostratigraphy Data',	'Morning Reports',	'CSV (Comma delimited)',	'Biostratigraphy Data from Morning Reports by Well',	1,	0,	'<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Morning_Report_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>MR_Biostratigraphy_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/></ROOT>',	'QueryTemplate',	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate(),	'EB7773D4-B17D-11D5-A285-000039DC3080', getdate())


	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	'MR_Biostratigraphy_Table',	'MR_Biostratigraphy_Table',	NULL,	'',	'',	getdate(), getdate() )


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('632726FE-4AAB-44F6-86F9-70BC48021285',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Bottom_Depth',	'Bottom Depth',	NULL,	5,	105,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('AAC5D9EC-16FD-464B-ACF1-9BE15FFE11BE',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Biostrat_Zone',	'Biostrat Zone Depth',	NULL,	1,	0,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('BAC73F82-3C7A-4260-A9E1-637D39D49A4C',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Seq',	'Seq',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('9C3140AC-200D-4769-B699-BF165269532E',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Top_Depth',	'Top Depth',	NULL,	5,	105,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('58220E80-4076-4A43-81AB-48BA54A72ECC',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Age',	'Age',	NULL,	1,	0,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8C88C625-178D-48E4-9C28-3AC7755C7B06',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Comments',	'Comments',	NULL,	1,	0,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('69816CF9-9E4F-413B-9BC4-A6E8475F00D3',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Report_Date',	'Report Date',	NULL,	4,	0,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('8A739ABB-D98F-4BB5-94D3-66547359786C',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'MRBAuto',	'MRBAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('52BBF247-A15B-41EB-8D09-D9510010E121',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'MRAuto',	'MRAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('234902FF-C61A-4FE7-8513-F452C1B9DAD3',	'016F0AF6-2CA0-4EF9-8396-EBF2E6067081',	0,	'Litho_Stratigraphy_Id',	'Litho_Stratigraphy_Id',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('CE92F6D2-B4D8-4E70-9B85-3698449AF52D',	1,	'BF5FA64A-C8C2-4122-8BAF-3E57FFF09790',	'52BBF247-A15B-41EB-8D09-D9510010E121',	NULL)	



	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('84C0DB91-8DD7-4774-922D-FB7D71219C8B',	'Well_Formation_Tops_Table',	'Well_Formation_Tops_Table_From_Biostratigraphy',	NULL,	'',	'',	getdate(), getdate() )


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('D5A06F82-F235-444A-A674-96586FD307F9',	'84C0DB91-8DD7-4774-922D-FB7D71219C8B',	0,	'FTAuto',	'FTAuto',	NULL,	7,	0,	1,	'', '',  getdate(), getdate())

	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('BF747271-AF1D-4B3F-8F24-AD316F490169',	'84C0DB91-8DD7-4774-922D-FB7D71219C8B',	0,	'FormationID',	'FormationID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('F18CB2F9-082C-4073-A008-E3F163956DBB',	1,	'D5A06F82-F235-444A-A674-96586FD307F9',	'234902FF-C61A-4FE7-8513-F452C1B9DAD3',	NULL)	


	insert into Table_names
	(TABLE_ID,	TABLE_NAME,	RWEB_ALIAS,	USER_ALIAS,	KEY_FIELD,	ALIAS_FIELD,	DATE_CREATED,	DATE_MODIFIED)
	values
	('CBEEB211-D8FD-4C9B-8B2F-A0CA6CB04318',	'LU_Formations',	'LU_Formations_From_Biostratigraphy',	NULL,	'',	'',	getdate(), getdate() )


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('FB32ED90-F933-49C2-B6D6-EFB74820C588',	'CBEEB211-D8FD-4C9B-8B2F-A0CA6CB04318',	0,	'Formation_Name',	'Formation Name',	NULL,	1,	0,	0,	'', 'Morning Reports/Biostratigraphy',  getdate(), getdate())


	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('B86FBE63-804D-4C75-872E-DD3BE7B8DF40',	'CBEEB211-D8FD-4C9B-8B2F-A0CA6CB04318',	0,	'FormationID',	'FormationID',	NULL,	2,	0,	1,	'', '',  getdate(), getdate())


	insert into Table_Links
	(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID, LU_GROUP_PREFIX)
	values
	('A70B30CC-52FF-4EC3-9DE2-C42866B52042',	1,	'B86FBE63-804D-4C75-872E-DD3BE7B8DF40',	'BF747271-AF1D-4B3F-8F24-AD316F490169' ,	NULL)	



	insert into Field_names
	(FIELD_ID,	TABLE_ID,	SEQUENCE,	FIELD_NAME,	RWEB_ALIAS,	USER_ALIAS,	DATA_TYPE,	UNIT_GROUP,	NO_QUERY,	DEFAULT_FORMAT,	FIELD_GROUP,	DATE_CREATED,	DATE_MODIFIED)
	values 
	('39905071-7A62-4C0E-8766-4106EDC91488',	'C7EC54FD-6202-4600-9C81-F3F1422ADC1B',	0,	'Biostratigraphy',	'DGR Biostratigraphy',	NULL,	8,	0,	0,	'', 'Morning Reports/Remarks',  getdate(), getdate())


	update QUERY_TEMPLATES set XML_FILE = '<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>True</IsHeader><IsUnit>True</IsUnit><Destination>Text File</Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>LU_Country</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Datum</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Geodetic_Ellipsoid</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_SideTrack_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Purpose</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Class_Well_Status</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platform_Slots</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Platforms</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypeLink_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_ContractorTypes_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_MasterContractors_From_Well</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Well_Elevations</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Morning_Report_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>MR_Biostratigraphy_Table</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>Well_Formation_Tops_Table_From_Biostratigraphy</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Formations_From_Biostratigraphy</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS/><TABLE_LINKS/></ROOT>' where QRY_TEMPLATEID = '12E03983-3F71-4073-8203-B8907B3B2929'


	
	----REX UPDATE-----------------------------------------------------------------------------------------------------------------
