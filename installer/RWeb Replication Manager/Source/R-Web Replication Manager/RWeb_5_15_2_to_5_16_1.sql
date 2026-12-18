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
declare	@newDBVer_Minor int set @newDBVer_Minor = 16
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
		and DBVer_Minor = 15 
		and ( DBVer_Build = 2)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

-- V5.16.0
if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Platforms' and C.name = 'Project_ID')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Platforms', 'Project_ID', 'uniqueidentifier null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Platforms ADD Project_ID uniqueidentifier NULL
	end 
	
	if @@error <> 0
	begin
		rollback tran
		return
	end

	ALTER TABLE [dbo].[Platforms]  WITH CHECK ADD  CONSTRAINT [FK_Platforms_Well_Projects] FOREIGN KEY([Project_ID])
	REFERENCES [dbo].[Well_Projects] ([Project_ID])

	ALTER TABLE [dbo].[Platforms] CHECK CONSTRAINT [FK_Platforms_Well_Projects]

	if @@error <> 0
	begin
		rollback tran
		return
	end

end


if not exists (select C.name from syscolumns C inner join sysobjects O on C.id = O.id where O.name = 'Well_Projects' and C.name = 'UTMZone')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Projects', 'UTMZone', 'bit null', 'all', null, 0, 0
		exec sp_repladdcolumn 'Well_Projects', 'GridName', 'nvarchar(50) null', 'all', null, 0, 0
	end
	else
	begin
		ALTER TABLE Well_Projects ADD UTMZone bit NULL
		ALTER TABLE Well_Projects ADD GridName nvarchar(50)  NULL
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