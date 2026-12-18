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
declare	@newDBVer_Minor int set @newDBVer_Minor = 15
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
		and DBVer_Minor = 15 
		and ( DBVer_Build = 1)
	if @@error <> 0
	begin
		rollback tran
		return
	end
end 

--FIX INTERPRETIVE TABLE
if not exists (select * from sysobjects where name = 'FK_Interpretive_Lithology_Table_tblSideTrack')
begin

	ALTER TABLE [dbo].[Interpretive_Lithology_Table]  WITH CHECK ADD  CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack] FOREIGN KEY([HoleId])
	REFERENCES [dbo].[tblSideTrack] ([HoleID])

	ALTER TABLE [dbo].[Interpretive_Lithology_Table] CHECK CONSTRAINT [FK_Interpretive_Lithology_Table_tblSideTrack]

end


-- V5.15.2
if exists (select name from sysobjects where name = 'WLPView_Attribute')
begin

	
	--update existing Tvsd view, set GraphType = 1
	declare @pvAtAuto as UniqueIdentifier
	declare csr Cursor for 
		select WLPView_Attribute.PVAtAuto from WLPView inner join WLPView_Attribute 
		on WLPView.PVAuto = WLPView_Attribute.PVAuto
		where WLPView.WRAuto is null and WLPView_Attribute.GraphType = 0

	open csr
	fetch next from csr into @pvAtAuto
	while @@fetch_status = 0
	begin
		update WLPView_Attribute set GraphType = 1 where PVAtAuto = @pvAtAuto
		fetch next from csr into @pvAtAuto
	end

	close csr
	deallocate csr


end


-- ============================================================================================
									IF @@Error <> 0 ROLLBACK
										   ELSE COMMIT
-- ============================================================================================

GO