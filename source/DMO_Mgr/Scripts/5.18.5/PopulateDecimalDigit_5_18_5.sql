
--INSERT DEFAULT DECIMAL DIGITS--
DECLARE @ProjectId as uniqueidentifier
DECLARE POS_CURSOR CURSOR FOR
Select Project_ID from Well_Projects order by Project_Name
OPEN POS_CURSOR
FETCH FROM POS_CURSOR INTO @ProjectId
WHILE @@FETCH_STATUS = 0
BEGIN
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('funcAutoCalc', '6AMDOL', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('funcAutoCalc', '6AMDFS', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Survey_Depth', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Inclination', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Azimuth', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'TVDRT', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'TVDSS', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Local_X', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Local_Y', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'UTM_X', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'UTM_Y', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Build_Rate', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Walk_Rate', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'DLS', @ProjectId, 2, 2, 2, 2)
	
	INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom)
	VALUES('Dir_Survey_Station', 'Vert_Section', @ProjectId, 2, 2, 2, 2)
	 
	FETCH NEXT FROM POS_CURSOR INTO @ProjectId
END
CLOSE POS_CURSOR
DEALLOCATE POS_CURSOR

 