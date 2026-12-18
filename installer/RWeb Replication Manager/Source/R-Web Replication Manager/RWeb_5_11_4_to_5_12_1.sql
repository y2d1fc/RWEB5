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
if exists (select name from sysobjects where name = 'tblAdmin')
begin
	update tblAdmin set DBVer_minor = 12, DBVer_Build = 1 where DBVer_Minor = 11 and DBVer_Build = 4
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

if exists (select name from sysobjects where name = 'Well_Table')
begin
	alter table Well_Table Add Basin nvarchar(50) null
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




