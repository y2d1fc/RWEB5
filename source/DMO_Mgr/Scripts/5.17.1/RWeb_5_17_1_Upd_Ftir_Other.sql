DECLARE @FOAuto uniqueidentifier
DECLARE @HoleId uniqueidentifier
DECLARE @Source nvarchar(10)
DECLARE @FromDepth float
DECLARE @ToDepth float
DECLARE @Comments nvarchar(255)
DECLARE @Name nvarchar(25)

DECLARE @FDAAuto uniqueidentifier
DECLARE @IdDetail uniqueidentifier


UPDATE ftir_other SET lithology = -1, lithology_qualifier = -1, lithologyname = '', bulktest = 0


DECLARE MY_CURSOR CURSOR 
	LOCAL STATIC READ_ONLY FORWARD_ONLY
FOR 
SELECT FOAuto, HoleId, Source, FromDepth, ToDepth, Comments, Name FROM ftir_other ORDER BY FOAuto ASC
OPEN MY_CURSOR
FETCH NEXT FROM MY_CURSOR INTO @FOAuto, @HoleId, @Source, @FromDepth, @ToDepth, @Comments, @Name
WHILE @@FETCH_STATUS = 0
BEGIN 
	INSERT INTO FTiR_DataAll (FDAAuto, HoleId, IdHeader, IdDetail, Source, Name, FromDepth, ToDepth, Comments, Lithology, Lithology_Qualifier, LithologyName, BulkTest)
	VALUES (NEWID(), @HoleId, @FOAuto, @FOAuto, @Source,  @Name, @FromDepth, @ToDepth, @Comments, -1, -1, '', 0)  
    
	FETCH NEXT FROM MY_CURSOR INTO @FOAuto, @HoleId, @Source, @FromDepth, @ToDepth, @Comments, @Name
END
CLOSE MY_CURSOR
DEALLOCATE MY_CURSOR


DECLARE MY_CURSOR CURSOR 
	LOCAL STATIC READ_ONLY FORWARD_ONLY
FOR 
SELECT FDAAuto, IdDetail FROM FTiR_DataAll ORDER BY IdDetail ASC
OPEN MY_CURSOR
FETCH NEXT FROM MY_CURSOR INTO @FDAAuto, @IdDetail
WHILE @@FETCH_STATUS = 0
BEGIN 
	UPDATE FTiR_Sample SET SourceId = @FDAAuto WHERE SourceId = @IdDetail
    
	FETCH NEXT FROM MY_CURSOR INTO @FDAAuto, @IdDetail
END
CLOSE MY_CURSOR
DEALLOCATE MY_CURSOR


--Update LU_Geodetic_Datum
UPDATE LU_Geodetic_Datum
  SET Geodetic_Datum = 'NAD83, GDA94, GDA2020'
  WHERE Datum_ID = 65 AND Geodetic_Datum = 'NAD83, GDA94'
  
 
 --Insert Well_Casing_Table in Table tbl_Unit_Conversions
 IF NOT EXISTS(SELECT [TableName] FROM [dbo].[tbl_Unit_Conversions] WHERE TableName = 'Well_Casing_Table' and FieldName = 'Casing_Depth')
 BEGIN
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
           ('Well_Casing_Table'
           ,'Casing_Depth'
           ,698
           ,698
           ,709
           ,709
           ,698
           ,105
           ,0)
 END 