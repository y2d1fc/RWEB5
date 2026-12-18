declare @isPublisher bit
set @isPublisher = 0
if OBJECT_ID('sysreplservers') is not null
	set @isPublisher = 1
	
-- add new fields on Well_Abandonment_Plug_Table
if exists (select name from sysobjects where name = 'Well_Abandonment_Plug_Table')
begin
	if @isPublisher = 1
	begin
		exec sp_repladdcolumn 'Well_Abandonment_Plug_Table', 'Plug_Name', 'nvarchar(15) null', 'all', null, 0, 0
	end
	else
	begin
		Alter Table Well_Abandonment_Plug_Table 
			add Plug_Name nvarchar(15) null
	end 
	if @@error <> 0
	begin
		rollback tran
		return
	end
end