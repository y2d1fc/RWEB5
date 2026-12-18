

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

-- ============================================================================================
									BEGIN TRANSACTION
-- ============================================================================================

-----------------------------------------------------------
--Updating RWeb Version
-----------------------------------------------------------
UPDATE tblAdmin SET DBVer_Minor = 11, DBVer_Build = 3 WHERE DBVer_Minor = 11 AND DBVer_Build = 2

UPDATE tbl_Unit_Conversions
	SET InternalUnits_Id = 1639 /* Update internal unit with degree*/
WHERE TableName = 'Morning_Report_Table' and Unit_Cat_Id = 165


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO