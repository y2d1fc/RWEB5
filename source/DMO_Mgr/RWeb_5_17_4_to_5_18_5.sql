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
declare	@newDBVer_Build int set @newDBVer_Build = 5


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
		and ( DBVer_Build = 4)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 


if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Table' and C.name = 'Date_off_Location')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Table', 'Date_off_Location', 'datetime null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Well_Table
		ADD Date_off_Location DATETIME NULL
	end 

	if @@error <> 0
	begin
		rollback tran
		return
	end
end

if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Morning_Report_Table' and C.name = 'Daily_Total_Cost')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Morning_Report_Table', 'Daily_Total_Cost', 'money null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Morning_Report_Table
		ADD Daily_Total_Cost  MONEY NULL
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

	


