

-- ============================================================================================
-- WARNING! 
-- Please make sure to select right database before running this script
-- ============================================================================================

DECLARE @@DBName VarChar (100)
SELECT @@DBName = DB_NAME()
EXEC sp_dboption @@DBName, 'select into/bulkcopy', 'true'

GO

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
--Updating RWeb Version
-----------------------------------------------------------
UPDATE tblAdmin SET DBVer_Minor = 11, DBVer_Build = 2 WHERE DBVer_Minor = 11 AND DBVer_Build = 1

-----------------------------------------------------------
--Formation Tops Upgrade
-----------------------------------------------------------
DECLARE @NewTableBasinID UNIQUEIDENTIFIER
DECLARE @NewBasinNameFieldID UNIQUEIDENTIFIER
DECLARE @NewBasinShortNameFieldID UNIQUEIDENTIFIER
DECLARE @NewBasinIDFieldID UNIQUEIDENTIFIER
DECLARE @NewBasinCountryIDFieldID UNIQUEIDENTIFIER
DECLARE @NewBasinDataSourceIDFieldID UNIQUEIDENTIFIER
DECLARE @NewBasinGeographicAreaFieldID UNIQUEIDENTIFIER

DECLARE @MAXSEQ INT

SELECT @NewTableBasinID = '{BD19443E-1E75-4490-AFB8-F986E61C6AAA}'
SELECT @NewBasinNameFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C61AA}'
SELECT @NewBasinShortNameFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C62AA}'
SELECT @NewBasinIDFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C63AA}'
SELECT @NewBasinCountryIDFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C64AA}'
SELECT @NewBasinDataSourceIDFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C65AA}'
SELECT @NewBasinGeographicAreaFieldID = '{BD19443E-1E75-4490-AFB8-F986E61C66AA}'

IF NOT EXISTS(SELECT TABLE_ID FROM TABLE_NAMES WHERE TABLE_ID = @NewTableBasinID)
	INSERT INTO TABLE_NAMES 
		(TABLE_ID, TABLE_NAME, RWEB_ALIAS, USER_ALIAS, KEY_FIELD, ALIAS_FIELD, DATE_CREATED, DATE_MODIFIED)
	VALUES
	  (@NewTableBasinID, 'LU_Basins', 'LU_Basins_From_Tops', NULL, 'BasinID', 'Basin_Name', GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinNameFieldID)
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, FIELD_GROUP, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinNameFieldID, @NewTableBasinID, 0, 'Basin_Name', 'Basin Name', 1, 0, 0, 'Formation Tops', GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinShortNameFieldID)
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinShortNameFieldID, @NewTableBasinID, 0, 'Basin_Short_Name', 'Basin Short Name', 1, 0, 0, GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinIDFieldID)
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinIDFieldID, @NewTableBasinID, 0, 'BasinID', 'BasinID', 2, 0, 0, GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinCountryIDFieldID)
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinCountryIDFieldID, @NewTableBasinID, 0, 'Country_ID', 'CountryID', 1, 0, 0, GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinDataSourceIDFieldID)	
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinDataSourceIDFieldID, @NewTableBasinID, 0, 'DataSourceID', 'DataSourceID', 7, 0, 1, GETDATE(), GETDATE())

IF NOT EXISTS(SELECT FIELD_ID FROM FIELD_NAMES WHERE FIELD_ID = @NewBasinGeographicAreaFieldID)
	INSERT INTO FIELD_NAMES (FIELD_ID, TABLE_ID, [SEQUENCE], FIELD_NAME, RWEB_ALIAS, DATA_TYPE, UNIT_GROUP, NO_QUERY, DATE_CREATED, DATE_MODIFIED)
		VALUES (@NewBasinGeographicAreaFieldID, @NewTableBasinID, 0, 'Geographic_Area', 'Geographic Area', 1, 0, 0, GETDATE(), GETDATE())

/*
Link for Formation Top 
<TABLE_LINK>
 <PrimaryTable>Well_Formation_Tops_Table_From_Sidetrack</PrimaryTable>
 <PrimaryField>FormationID</PrimaryField>
 <PrimaryOuter>False</PrimaryOuter>
 <ForeignTable>LU_Formations_From_Sidetrack</ForeignTable>
 <ForeignField>FormationID</ForeignField>
 <ForeignOuter>False</ForeignOuter>
 </TABLE_LINK>
*/

IF NOT EXISTS(SELECT SEQ FROM TABLE_LINKS WHERE SEQ = 999 AND PRIMARY_FIELD_ID = '{AA9C8985-3048-440E-A357-DF2AE92DA294}'
	AND FOREIGN_FIELD_ID = '{E9D56EFC-80FE-4F76-BE6B-5C83248C8DAA}')
	INSERT INTO TABLE_LINKS (SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID)
		VALUES (999, '{AA9C8985-3048-440E-A357-DF2AE92DA294}', '{E9D56EFC-80FE-4F76-BE6B-5C83248C8DAA}')

/*
<TABLE_LINK>
 <PrimaryTable>LU_Formations_From_Sidetrack</PrimaryTable>
 <PrimaryField>DataSourceID</PrimaryField>
 <PrimaryOuter>False</PrimaryOuter>
 <ForeignTable>LU_UserSet_From_Sidetrack</ForeignTable>
 <ForeignField>DataSourceID</ForeignField>
 <ForeignOuter>False</ForeignOuter>
 </TABLE_LINK>
*/

IF NOT EXISTS(SELECT SEQ FROM TABLE_LINKS WHERE SEQ = 998 AND PRIMARY_FIELD_ID = '{A7C338F6-F2B7-4B1F-A5DF-1F3A4C1EA4E3}'
	AND FOREIGN_FIELD_ID = '{3E3E7F54-ABDC-4557-A7CB-DABB12CCDA50}')
	INSERT INTO TABLE_LINKS (SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID)
		VALUES (998, '{A7C338F6-F2B7-4B1F-A5DF-1F3A4C1EA4E3}', '{3E3E7F54-ABDC-4557-A7CB-DABB12CCDA50}')

/*
<TABLE_LINK>
 <PrimaryTable>LU_UserSet_From_Sidetrack</PrimaryTable>
 <PrimaryField>DataSourceID</PrimaryField>
 <PrimaryOuter>False</PrimaryOuter>
 <ForeignTable>tblDataSource</ForeignTable>
 <ForeignField>DataSourceID</ForeignField>
 <ForeignOuter>False</ForeignOuter>
 </TABLE_LINK>
*/

IF NOT EXISTS(SELECT SEQ FROM TABLE_LINKS WHERE SEQ = 997 AND PRIMARY_FIELD_ID = '{3E3E7F54-ABDC-4557-A7CB-DABB12CCDA50}'
	AND FOREIGN_FIELD_ID = '{789F2568-0A27-4A4B-9A55-DE414245B9BB}')
	INSERT INTO TABLE_LINKS (SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID)
		VALUES (997, '{3E3E7F54-ABDC-4557-A7CB-DABB12CCDA50}', '{789F2568-0A27-4A4B-9A55-DE414245B9BB}')

/*
<TABLE_LINK>
 <PrimaryTable>tblDataSource</PrimaryTable>
 <PrimaryField>DataSourceID</PrimaryField>
 <PrimaryOuter>False</PrimaryOuter>
 <ForeignTable>LU_Basins_From_Tops</ForeignTable>
 <ForeignField>DataSourceID</ForeignField>
 <ForeignOuter>False</ForeignOuter>
 </TABLE_LINK>
*/

IF NOT EXISTS(SELECT SEQ FROM TABLE_LINKS WHERE SEQ = 996 AND PRIMARY_FIELD_ID = '{789F2568-0A27-4A4B-9A55-DE414245B9BB}'
	AND FOREIGN_FIELD_ID = @NewBasinDataSourceIDFieldID)
	INSERT INTO TABLE_LINKS (SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID)
		VALUES (996, '{789F2568-0A27-4A4B-9A55-DE414245B9BB}', @NewBasinDataSourceIDFieldID)


/*
- <ROOT>
- <HEADER>
- <VERSION>
<Major>1</Major>
<Minor>0</Minor>
</VERSION>
<SQLFromClause />
<LogicalFilterOperator>0</LogicalFilterOperator>
<ExportFileName />
<IsHeader>False</IsHeader>
<IsUnit>False</IsUnit>
<Destination />
</HEADER>
- <TABLES>
- <TABLE>
<TableAlias>Well_Projects</TableAlias>
<IsWellSelector>True</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>Well_Table</TableAlias>
<IsWellSelector>True</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>tblSideTrack</TableAlias>
<IsWellSelector>True</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>Well_Formation_Tops_Table_From_Sidetrack</TableAlias>
<IsWellSelector>False</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>LU_Formations_From_Sidetrack</TableAlias>
<IsWellSelector>False</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>LU_UserSet_From_Sidetrack</TableAlias>
<IsWellSelector>False</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>tblDataSource</TableAlias>
<IsWellSelector>False</IsWellSelector>
</TABLE>
- <TABLE>
<TableAlias>LU_Basins_From_Tops</TableAlias>
<IsWellSelector>False</IsWellSelector>
</TABLE>
</TABLES>
<FIELD_FILTERS />
<SORTS />
- <VIEW_FIELDS />
<GRAPH />
<TABLE_LINKS />
- <SQL>
<Select />
<From />
<Where />
<Order />
</SQL>
- <TEMPLATE_INFO>
<TemplateID>{F8DFEC16-54C2-497E-B946-191E9C375BDD}</TemplateID>
<CustomName>Formation Tops vs. Nearby Wells</CustomName>
<Description>Formation Tops data</Description>
<TemplateType>Well Data</TemplateType>
<GroupID>{74467B74-1193-48A4-AA76-2B6477A175E6}</GroupID>
<GroupName>New Templates</GroupName>
<RecordType>QueryTemplate</RecordType>
<ExportFormat>CSV (Comma delimited)</ExportFormat>
<IsInternal>True</IsInternal>
<IsPrivate>False</IsPrivate>
<IsReadOnly>False</IsReadOnly>
<CreatedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</CreatedBy>
<CreatedDate>20080616</CreatedDate>
<ModifiedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ModifiedBy>
<ModifiedDate>20080616</ModifiedDate>
<ExportedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ExportedBy>
<ExportedDate>20080616</ExportedDate>
</TEMPLATE_INFO>
</ROOT>
*/


DECLARE @@QRYTEMPLATEID UniqueIdentifier

SELECT @@QRYTEMPLATEID = QRY_TEMPLATEID FROM QUERY_TEMPLATES WHERE CUSTOM_NAME = 'Formation Tops'

--DECLARE @@DBName VarChar (100)
--SELECT @@DBName = DB_NAME()

DECLARE @PART1 VarChar(8000)
SELECT @PART1 = '<ROOT><HEADER><VERSION><Major>1</Major><Minor>0</Minor></VERSION><SQLFromClause></SQLFromClause><LogicalFilterOperator>0</LogicalFilterOperator><ExportFileName></ExportFileName><IsHeader>False</IsHeader><IsUnit>False</IsUnit><Destination></Destination></HEADER><TABLES><TABLE><TableAlias>Well_Projects</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Table</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>tblSideTrack</TableAlias><IsWellSelector>True</IsWellSelector></TABLE><TABLE><TableAlias>Well_Formation_Tops_Table_From_Sidetrack</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Formations_From_Sidetrack</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_UserSet_From_Sidetrack</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>tblDataSource</TableAlias><IsWellSelector>False</IsWellSelector></TABLE><TABLE><TableAlias>LU_Basins_From_Tops</TableAlias><IsWellSelector>False</IsWellSelector></TABLE></TABLES><FIELD_FILTERS/><SORTS/><VIEW_FIELDS />'


DECLARE @PART2 VarChar(8000)
SELECT @PART2 = '<GRAPH/><TABLE_LINKS /><SQL><Select></Select><From></From><Where></Where><Order></Order></SQL><TEMPLATE_INFO><TemplateID>{F8DFEC16-54C2-497E-B946-191E9C375BDD}</TemplateID><CustomName>Formation Tops vs. Nearby Wells</CustomName><Description>Formation Tops data</Description><TemplateType>Well Data</TemplateType><GroupID>{74467B74-1193-48A4-AA76-2B6477A175E6}</GroupID><GroupName>New Templates</GroupName><RecordType>QueryTemplate</RecordType><ExportFormat>CSV (Comma delimited)</ExportFormat><IsInternal>True</IsInternal><IsPrivate>False</IsPrivate><IsReadOnly>False</IsReadOnly><CreatedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</CreatedBy><CreatedDate>20080616</CreatedDate><ModifiedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ModifiedBy><ModifiedDate>20080616</ModifiedDate><ExportedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ExportedBy><ExportedDate>20080616</ExportedDate></TEMPLATE_INFO></ROOT>'


--EXEC sp_dboption @@DBName, 'select into/bulkcopy', 'true'
--GO
DECLARE @ptrval binary(16)
SELECT @ptrval = TEXTPTR(XML_FILE)
FROM QUERY_TEMPLATES
WHERE QUERY_TEMPLATES.QRY_TEMPLATEID = @@QRYTEMPLATEID
UPDATETEXT QUERY_TEMPLATES.XML_FILE @ptrval 0 NULL @PART1

DECLARE @INDEX INT
SELECT @INDEX = LEN(@PART1)

--DECLARE @ptrval binary(16)
SELECT @ptrval = TEXTPTR(XML_FILE)
FROM QUERY_TEMPLATES
WHERE QUERY_TEMPLATES.QRY_TEMPLATEID = @@QRYTEMPLATEID
UPDATETEXT QUERY_TEMPLATES.XML_FILE @ptrval @INDEX 0 @PART2


--EXEC sp_dboption @@DBName, 'select into/bulkcopy', 'false'

-----------------------------------------------------------
--Rename Mud Log Data to Mud Log Drilling Data
-----------------------------------------------------------
UPDATE QUERY_TEMPLATES 
  SET CUSTOM_NAME = 'Mud Log Drilling Data', BASE_TYPE = 'Mud Log Drilling Data', [DESCRIPTION] = 'Mud Log Drilling Data by Well'
WHERE CUSTOM_NAME = 'Mud Log Data'

-----------------------------------------------------------
--Add Mud Log Gas Data REX Template
-----------------------------------------------------------
/*Promote Columns*/

UPDATE FIELD_NAMES SET FIELD_GROUP = 'Mud Log Data'
  FROM FIELD_NAMES 
    INNER JOIN TABLE_NAMES ON FIELD_NAMES.TABLE_ID = TABLE_NAMES.TABLE_ID
  WHERE TABLE_NAME = 'tblMLGasData' 
   AND (FIELD_NAME = 'LagDepthMD' OR FIELD_NAME = 'TotalGas')


/*
Link for Mud Log Gas Data
- <TABLE_LINK>
 <PrimaryTable>tblSideTrack</PrimaryTable>
 <PrimaryField>HoleID</PrimaryField>
 <PrimaryOuter>False</PrimaryOuter>
 <ForeignTable>tblMLGasData</ForeignTable>
 <ForeignField>HoleID</ForeignField>
 <ForeignOuter>False</ForeignOuter>
 </TABLE_LINK>
*/

IF NOT EXISTS(SELECT SEQ FROM TABLE_LINKS WHERE SEQ = 1 AND PRIMARY_FIELD_ID = '{5BB4937B-981E-4832-83B8-EBD470F1D7FC}'
	AND FOREIGN_FIELD_ID = '{69CF3575-B953-4B9D-BD0E-CD1872A9099C}')	
	INSERT INTO TABLE_LINKS (SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID)
		VALUES (1, '{5BB4937B-981E-4832-83B8-EBD470F1D7FC}', '{69CF3575-B953-4B9D-BD0E-CD1872A9099C}')

/*
- <ROOT>
- <HEADER>
- <VERSION>
 <Major>1</Major>
 <Minor>0</Minor>
 </VERSION>
 <SQLFromClause />
 <LogicalFilterOperator>0</LogicalFilterOperator>
 <ExportFileName />
 <IsHeader>True</IsHeader>
 <IsUnit>True</IsUnit>
 <Destination>Text File</Destination>
 </HEADER>
- <TABLES>
- <TABLE>
 <TableAlias>Well_Projects</TableAlias>
 <IsWellSelector>True</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>Well_Table</TableAlias>
 <IsWellSelector>True</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>tblSideTrack</TableAlias>
 <IsWellSelector>True</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>tblMLGasData</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Country</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Geodetic_Datum</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Geodetic_Ellipsoid</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Class_SideTrack_Status</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Class_Well_Purpose</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Class_Well_Status</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>Platform_Slots</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>Platforms</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_ContractorTypeLink_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_ContractorTypes_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_MasterContractors_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
- <TABLE>
 <TableAlias>LU_Well_Elevations</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
 </TABLES>
 <FIELD_FILTERS />
 <SORTS />
 <VIEW_FIELDS />
 <GRAPH />
- <TABLE_LINKS />
- <SQL>
 <Select />
 <From />
 <Where />
 <Order />
 </SQL>
- <TEMPLATE_INFO>
 <TemplateID>{35ED4994-7DED-4723-990D-3BA073F99E01}</TemplateID>
 <CustomName>Mud Log Gas Data</CustomName>
 <Description>Gas Data from Imported Mud Logs</Description>
 <TemplateType>Gas Data</TemplateType>
 <GroupID>{74467B74-1193-48A4-AA76-2B6477A175E6}</GroupID>
 <GroupName>New Templates</GroupName>
 <RecordType>QueryTemplate</RecordType>
 <ExportFormat>CSV (Comma delimited)</ExportFormat>
 <IsInternal>True</IsInternal>
 <IsPrivate>False</IsPrivate>
 <IsReadOnly>False</IsReadOnly>
 <CreatedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</CreatedBy>
 <CreatedDate>20080121</CreatedDate>
 <ModifiedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ModifiedBy>
 <ModifiedDate>20080121</ModifiedDate>
 <ExportedBy>{EB7773D3-B17D-11D5-A285-000039DC3080}</ExportedBy>
 <ExportedDate>20080121</ExportedDate>
 </TEMPLATE_INFO>
 </ROOT>
*/

DECLARE @XML AS NVARCHAR(4000)
SELECT @XML = '<ROOT>
<HEADER>
<VERSION>
 <Major>1</Major>
 <Minor>0</Minor>
</VERSION>
 <SQLFromClause />
 <LogicalFilterOperator>0</LogicalFilterOperator>
 <ExportFileName />
 <IsHeader>True</IsHeader>
 <IsUnit>True</IsUnit>
 <Destination>Text File</Destination>
 </HEADER>
<TABLES>
<TABLE>
 <TableAlias>Well_Projects</TableAlias>
 <IsWellSelector>True</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>Well_Table</TableAlias>
 <IsWellSelector>True</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>tblSideTrack</TableAlias>
 <IsWellSelector>True</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>tblMLGasData</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Country</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Geodetic_Datum</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Geodetic_Ellipsoid</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Class_SideTrack_HoleType</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Class_SideTrack_Purpose</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Class_SideTrack_Status</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Class_Well_Purpose</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Class_Well_Status</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>Platform_Slots</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>Platforms</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_ContractorTypeLink_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_ContractorTypes_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_MasterContractors_From_Well</TableAlias>
 <IsWellSelector>False</IsWellSelector>
</TABLE>
<TABLE>
 <TableAlias>LU_Well_Elevations</TableAlias>
 <IsWellSelector>False</IsWellSelector>
 </TABLE>
</TABLES>
 <FIELD_FILTERS />
 <SORTS />
 <VIEW_FIELDS />
 <GRAPH />
<TABLE_LINKS />
<SQL>
 <Select />
 <From />
 <Where />
 <Order />
 </SQL>
</ROOT>'

IF NOT EXISTS(SELECT QRY_TEMPLATEID FROM QUERY_TEMPLATES WHERE QRY_GROUPID = '74467B74-1193-48A4-AA76-2B6477A175E6'
	AND CUSTOM_NAME = 'Mud Log Gas Data')
	INSERT INTO QUERY_TEMPLATES
	 (QRY_GROUPID, CUSTOM_NAME, BASE_TYPE, EXPORT_FORMAT, [DESCRIPTION],
	   INTERNAL, PRIVATE, XML_FILE, RECORD_TYPE, CREATED_BY, CREATE_DATE, MODIFIED_BY, MODIFIED_DATE)
	VALUES
	 ('74467B74-1193-48A4-AA76-2B6477A175E6', 'Mud Log Gas Data', 'Gas Data', 'CSV (Comma delimited)', 'Gas Data from Imported Mud Logs',
	   1, 0, @XML, 'QueryTemplate', 'EB7773D4-B17D-11D5-A285-000039DC3080', GETDATE(), 'EB7773D4-B17D-11D5-A285-000039DC3080', GETDATE())

-----------------------------------------------------------
--More Units
-----------------------------------------------------------

DECLARE @LU_ID_MAX INT
DECLARE @LU_ID_MAX2 INT
DECLARE @UNIT_ID_MAX INT

DECLARE @ERRMSG VARCHAR(60)
DECLARE @ERRSEVERITY INT
DECLARE @ERRSTATE INT
DECLARE @ERRASSERTSTATUS INT

DECLARE @PSIUNITNAME CHAR(4)
DECLARE @PSIGUNITNAME CHAR(4)
DECLARE @PSIGUNITLONGNAME VARCHAR(40)
DECLARE @KPAAUNITNAME CHAR(4)
DECLARE @KPAAUNITLONGNAME VARCHAR(40)
DECLARE @KPAGUNITNAME CHAR(4)
DECLARE @KPAGUNITLONGNAME VARCHAR(40)
DECLARE @PSIAUNITNAME CHAR(4)
DECLARE @PSIAUNITLONGNAME VARCHAR(40)

SET @ERRSEVERITY = 16
SET @ERRSTATE = 1
SET @ERRASSERTSTATUS = 0

SET @PSIUNITNAME = 'psi'
SET @PSIGUNITNAME = 'psig'
SET @PSIGUNITLONGNAME = 'pounds/square inch gauge'
SET @KPAAUNITNAME = 'kPaa'
SET @KPAAUNITLONGNAME = 'kilopascals absolute'
SET @KPAGUNITNAME = 'kPag'
SET @KPAGUNITLONGNAME = 'kilopascals gauge'
SET @PSIAUNITNAME = 'psia'
SET @PSIAUNITLONGNAME = 'pounds/square inch absolute'

-- Declare Unit Variable
DECLARE @LU_Id_698 INT
DECLARE @LU_Id_709 INT
DECLARE @LU_Id_1024 INT
DECLARE @LU_Id_1026 INT
DECLARE @LU_Id_1028 INT
DECLARE @LU_Id_1052 INT
DECLARE @LU_Id_1053 INT
DECLARE @LU_Id_1055 INT
DECLARE @LU_Id_1338 INT
DECLARE @LU_Id_1650 INT

SET @LU_Id_698 = 698
SET @LU_Id_709 = 709
SET @LU_Id_1024 = 1024
SET @LU_Id_1026 = 1026
SET @LU_Id_1028 = 1028
SET @LU_Id_1052 = 1052
SET @LU_Id_1053 = 1053
SET @LU_Id_1055 = 1055
SET @LU_Id_1338 = 1338
SET @LU_Id_1650 = 1650


-- Create temporary table
CREATE TABLE #AssertionList(AssertId INT,AssertName1 VARCHAR(20),AssertName2 VARCHAR(20))
DECLARE @c1 INT
DECLARE @c2 VARCHAR(20)
DECLARE @c3 VARCHAR(20)

-- LU_Units assertion
INSERT INTO #AssertionList VALUES (@LU_Id_698,'m','')
INSERT INTO #AssertionList VALUES (@LU_Id_709,'ft','')
INSERT INTO #AssertionList VALUES (@LU_Id_1024,'Pa','')
INSERT INTO #AssertionList VALUES (@LU_Id_1026,@PSIUNITNAME,'')
INSERT INTO #AssertionList VALUES (@LU_Id_1028,'kPa','')
INSERT INTO #AssertionList VALUES (@LU_Id_1052,'Pa/m','')
INSERT INTO #AssertionList VALUES (@LU_Id_1053,'psi/ft','')
INSERT INTO #AssertionList VALUES (@LU_Id_1055,'kPa/m','')
INSERT INTO #AssertionList VALUES (@LU_Id_1338,@PSIUNITNAME,'')
INSERT INTO #AssertionList VALUES (@LU_Id_1650,'psi/m','')

DECLARE @assertion_cursor CURSOR
SET @assertion_cursor = CURSOR FOR SELECT * FROM #AssertionList
OPEN @assertion_cursor
FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	WHILE (@@FETCH_STATUS=0)
	BEGIN
		IF(@@FETCH_STATUS<>-2)
		BEGIN
			IF NOT EXISTS (SELECT LU_Id,Unit_Name FROM LU_Units WHERE LU_Id = @c1 AND Unit_Name = @c2)
			BEGIN
				SET @ERRMSG = 'Unit name ' + @c2 + ' - #' + CAST(@c1 AS VARCHAR(5)) + ' expected'
				RAISERROR (@ERRMSG,@ERRSEVERITY,@ERRSTATE) WITH SETERROR
				SET @ERRASSERTSTATUS = @@ERROR 
				BREAK
			END
		END
		FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	END
CLOSE @assertion_cursor
DEALLOCATE @assertion_cursor
DELETE FROM #AssertionList

-- Declare Unit_Id variables
DECLARE @Unit_Id_652 INT
DECLARE @Unit_Id_653 INT
DECLARE @Unit_Id_646 INT


SET @Unit_Id_652 = 652
SET @Unit_Id_653 = 653
SET @Unit_Id_646 = 646

-- Posc_Conv assertion
INSERT INTO #AssertionList VALUES (@Unit_Id_652,@PSIAUNITNAME,'Pa')
INSERT INTO #AssertionList VALUES (@Unit_Id_653,@PSIGUNITNAME,'Pa')
INSERT INTO #AssertionList VALUES (@Unit_Id_646,@PSIUNITNAME,'Pa')

SET @assertion_cursor = CURSOR FOR SELECT * FROM #AssertionList
OPEN @assertion_cursor
FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	WHILE (@@FETCH_STATUS=0)
	BEGIN
		IF(@@FETCH_STATUS<>-2)
		BEGIN
			IF NOT EXISTS (SELECT Unit_Id,ref_customary_unit_of_measure,ref_si_unit_of_measure FROM Posc_Conv WHERE Unit_Id = @c1 AND ref_customary_unit_of_measure = @c2 AND ref_si_unit_of_measure=@c3)
			BEGIN
				SET @ERRMSG = 'Unit si=' + @c2 +',custom=' + @c3 + '(#' + CAST(@c1 AS VARCHAR(5)) + ') expected'
				RAISERROR (@ERRMSG,@ERRSEVERITY,@ERRSTATE) WITH SETERROR
				SET @ERRASSERTSTATUS = @@ERROR 
				BREAK
			END
		END
		FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	END
CLOSE @assertion_cursor
DEALLOCATE @assertion_cursor
DELETE FROM #AssertionList

-- Declare Unit_Cat_Id variables
DECLARE @Unit_Cat_Id_53 INT
DECLARE @Unit_Cat_Id_105 INT
DECLARE @Unit_Cat_Id_169 INT
DECLARE @Unit_Cat_Id_171 INT
DECLARE @Unit_Cat_Id_220 INT


SET @Unit_Cat_Id_53 = 53
SET @Unit_Cat_Id_105 = 105
SET @Unit_Cat_Id_169 = 169
SET @Unit_Cat_Id_171 = 171
SET @Unit_Cat_Id_220 = 220
-- LU_Unit_Categories assertion
INSERT INTO #AssertionList VALUES (@Unit_Cat_Id_53,'draft','')
INSERT INTO #AssertionList VALUES (@Unit_Cat_Id_105,'length','')
INSERT INTO #AssertionList VALUES (@Unit_Cat_Id_169,'pressure','')
INSERT INTO #AssertionList VALUES (@Unit_Cat_Id_171,'pressure gradient','')
INSERT INTO #AssertionList VALUES (@Unit_Cat_Id_220,'stress','')

SET @assertion_cursor = CURSOR FOR SELECT * FROM #AssertionList
OPEN @assertion_cursor
FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	WHILE (@@FETCH_STATUS=0)
	BEGIN
		IF(@@FETCH_STATUS<>-2)
		BEGIN
			IF NOT EXISTS (SELECT Unit_Cat_Id,Unit_Cat_Name FROM LU_Unit_Categories WHERE Unit_Cat_Id = @c1 AND Unit_Cat_Name = @c2)
			BEGIN
				SET @ERRMSG = 'Unit Category ' + @c2 + '(#' + CAST(@c1 AS VARCHAR(5)) + ') expected'
				RAISERROR (@ERRMSG,@ERRSEVERITY,@ERRSTATE) WITH SETERROR
				SET @ERRASSERTSTATUS = @@ERROR 
				BREAK
			END
		END
		FETCH NEXT FROM @assertion_cursor INTO @c1,@c2,@c3
	END
CLOSE @assertion_cursor
DEALLOCATE @assertion_cursor

DROP TABLE #AssertionList

UPDATE LU_Units SET Unit_ID = @Unit_Id_652, Unit_Name=@PSIAUNITNAME, Unit_LongName=@PSIAUNITLONGNAME WHERE LU_Id =@LU_Id_1338
UPDATE LU_Units SET Unit_ID = @Unit_Id_652, Unit_Name=@PSIAUNITNAME, Unit_LongName=@PSIAUNITLONGNAME WHERE LU_Id =@LU_Id_1026

DELETE FROM Posc_Conv WHERE Unit_Id = @Unit_Id_646

-- +1
-- Add 2 new LU_Units with Unit_Id 653
SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS
IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Id = @Unit_Id_653 AND Unit_Cat_Id = @Unit_Cat_Id_220 AND Unit_Name = @PSIGUNITNAME AND Unit_LongName = @PSIGUNITLONGNAME AND SI_Flag = 0) 	
	INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @Unit_Id_653, @Unit_Cat_Id_220, @PSIGUNITNAME, @PSIGUNITLONGNAME, 0)

-- +2
SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS
SET @LU_ID_MAX2 = @LU_ID_MAX + 1
IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Id = @Unit_Id_653 AND Unit_Cat_Id = @Unit_Cat_Id_169 AND Unit_Name = @PSIGUNITNAME AND Unit_LongName = @PSIGUNITLONGNAME AND SI_Flag = 0)
	INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @Unit_Id_653, @Unit_Cat_Id_169, @PSIGUNITNAME, @PSIGUNITLONGNAME, 0)		

-- Add Posc_Conv
-- Add 3 LU_Units with reference to new Posc_Conv
-- Update tbl_Unit_Conversions
SELECT @UNIT_ID_MAX = MAX(UNIT_ID) FROM POSC_CONV
IF NOT EXISTS(SELECT ref_customary_unit_of_measure FROM Posc_Conv WHERE ref_customary_unit_of_measure = @KPAAUNITNAME AND ref_si_unit_of_measure = 'Pa' 
AND factor_a = 0 AND factor_b = 1000 AND factor_c = 1 AND factor_d = 0)
	INSERT INTO Posc_Conv (ref_customary_unit_of_measure, ref_si_unit_of_measure, factor_a, factor_b, factor_c, factor_d, Unit_Id)
	VALUES (@KPAAUNITNAME, 'Pa', 0, 1000, 1, 0, @UNIT_ID_MAX + 1)
	
	-- +3
	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_53 AND Unit_Name = @KPAAUNITNAME AND Unit_LongName = @KPAAUNITLONGNAME AND SI_Flag = 0)
		INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_53, @KPAAUNITNAME, @KPAAUNITLONGNAME, 0)

		
	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_169 AND Unit_Name = @KPAAUNITNAME AND Unit_LongName = @KPAAUNITLONGNAME AND SI_Flag = 0)
		BEGIN
			-- +4
			INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_169, @KPAAUNITNAME, @KPAAUNITLONGNAME, 0)
			UPDATE tbl_Unit_Conversions SET MetricUnits_Id=@LU_ID_MAX + 1 WHERE TableName ='Wireline_Pressure_Data_Table' AND FieldName ='Hydrostatic_After_psia'
			UPDATE tbl_Unit_Conversions SET MetricUnits_Id=@LU_ID_MAX + 1 WHERE TableName ='Wireline_Pressure_Data_Table' AND FieldName ='Hydrostatic_before_psia'
		END

	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_220 AND Unit_Name = @KPAAUNITNAME AND Unit_LongName = @KPAAUNITLONGNAME AND SI_Flag = 0)
		-- +5
		INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_220, @KPAAUNITNAME, @KPAAUNITLONGNAME, 0)
	
-- Add Posc_Conv
-- Add 3 LU_Units with reference to new Posc_Conv
-- Update tbl_Unit_Conversions
SELECT @UNIT_ID_MAX = MAX(UNIT_ID) FROM POSC_CONV		
IF NOT EXISTS(SELECT ref_customary_unit_of_measure FROM Posc_Conv WHERE ref_customary_unit_of_measure = @KPAGUNITNAME AND ref_si_unit_of_measure = 'Pa' 
AND factor_a = 101325 AND factor_b = 1000 AND factor_c = 1 AND factor_d = 0)
	INSERT INTO Posc_Conv (ref_customary_unit_of_measure, ref_si_unit_of_measure, factor_a, factor_b, factor_c, factor_d, Unit_Id)
	VALUES (@KPAGUNITNAME, 'Pa', 101325, 1000, 1, 0, @UNIT_ID_MAX + 1)

	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS 
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_53 AND Unit_Name = @KPAGUNITNAME AND Unit_LongName = @KPAGUNITLONGNAME AND SI_Flag = 0)
		-- +6
		INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_53, @KPAGUNITNAME, @KPAGUNITLONGNAME, 0)

	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS 
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_169 AND Unit_Name = @KPAGUNITNAME AND Unit_LongName = @KPAGUNITLONGNAME AND SI_Flag = 0)
		BEGIN
			-- +7
			INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_169, @KPAGUNITNAME, @KPAGUNITLONGNAME, 0)
			UPDATE tbl_Unit_Conversions SET MetricUnits_Id=@LU_ID_MAX + 1, ImperialUnits_Id=@LU_ID_MAX2, API_Units_Id=@LU_ID_MAX2, CustomUnits_Id=@LU_ID_MAX2 WHERE TableName ='Wireline_Pressure_Data_Table' AND FieldName ='Hydrostatic_After_psig'
			UPDATE tbl_Unit_Conversions SET MetricUnits_Id=@LU_ID_MAX + 1, ImperialUnits_Id=@LU_ID_MAX2, API_Units_Id=@LU_ID_MAX2, CustomUnits_Id=@LU_ID_MAX2 WHERE TableName ='Wireline_Pressure_Data_Table' AND FieldName ='Hydrostatic_Before_psig'
		END

	SELECT @LU_ID_MAX = MAX(LU_ID) FROM LU_UNITS 
	IF NOT EXISTS(SELECT Unit_Id FROM LU_UNITS WHERE Unit_Cat_Id = @Unit_Cat_Id_220 AND Unit_Name = @KPAGUNITNAME AND Unit_LongName = @KPAGUNITLONGNAME AND SI_Flag = 0)
		-- +8
		INSERT INTO LU_Units (LU_Id, Unit_Id, Unit_Cat_Id, Unit_Name, Unit_LongName, SI_Flag) VALUES (@LU_ID_MAX + 1, @UNIT_ID_MAX + 1, @Unit_Cat_Id_220, @KPAGUNITNAME, @KPAGUNITLONGNAME, 0)

-- tbl_Unit_Conversions table

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'CaptionOffsetX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'CaptionOffsetX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'CaptionOffsetY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'CaptionOffsetY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'DepthEnd')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'DepthEnd', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'DepthStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'DepthStart', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'Gradient')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'Gradient', @LU_Id_1052, @LU_Id_1055, @LU_Id_1053, @LU_Id_1053, @LU_Id_1650, @Unit_Cat_Id_171, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'PressureEnd')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'PressureEnd', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'PressureStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'PressureStart', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Gradient' AND FieldName = 'YSection')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Gradient', 'YSection', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_GradientPoints' AND FieldName = 'Xcor')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_GradientPoints', 'Xcor', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_GradientPoints' AND FieldName = 'Ycor')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_GradientPoints', 'Ycor', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Line' AND FieldName = 'DepthEnd')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Line', 'DepthEnd', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Line' AND FieldName = 'DepthStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Line', 'DepthStart', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Line' AND FieldName = 'PressureEnd')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Line', 'PressureEnd', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Line' AND FieldName = 'PressureStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Line', 'PressureStart', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Plot' AND FieldName = 'LabelOffsetX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Plot', 'LabelOffsetX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Plot' AND FieldName = 'LabelOffsetY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Plot', 'LabelOffsetY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Plot' AND FieldName = 'LegendOffsetX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Plot', 'LegendOffsetX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Plot' AND FieldName = 'LegendOffsetY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Plot', 'LegendOffsetY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'AxisMaxY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'AxisMaxY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'AxisMinX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'AxisMinX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'AxisMinY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'AxisMinY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'MinorUnitX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'MinorUnitX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'MinorUnitY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'MinorUnitY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'UnitX')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'UnitX', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotAxis' AND FieldName = 'UnitY')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotAxis', 'UnitY', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'ShiftDepth')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'ShiftDepth', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'ShiftPressure')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'ShiftPressure', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'TrendA_X')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'TrendA_X', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'TrendA_Y')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'TrendA_Y', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'TrendB_X')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'TrendB_X', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_PlotSeries' AND FieldName = 'TrendB_Y')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_PlotSeries', 'TrendB_Y', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Text' AND FieldName = 'DepthStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Text', 'DepthStart', @LU_Id_698, @LU_Id_698, @LU_Id_709, @LU_Id_709, @LU_Id_698, @Unit_Cat_Id_105, 0)

IF NOT EXISTS(SELECT TableName FROM tbl_Unit_Conversions WHERE TableName = 'WLPView_Text' AND FieldName = 'PressureStart')
	INSERT INTO tbl_Unit_Conversions (TableName, FieldName, InternalUnits_Id, MetricUnits_Id, ImperialUnits_Id, API_Units_Id, CustomUnits_Id, Unit_Cat_Id, HasNoUnits)
		VALUES ('WLPView_Text', 'PressureStart', @LU_Id_1024, @LU_Id_1028, @LU_Id_1026, @LU_Id_1026, @LU_Id_1026, @Unit_Cat_Id_169, 0)


-- ============================================================================================
									IF @@Error <> 0 OR @ERRASSERTSTATUS <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO

DECLARE @@DBName VarChar (100)
SELECT @@DBName = DB_NAME()
EXEC sp_dboption @@DBName, 'select into/bulkcopy', 'false'

GO