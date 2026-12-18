
IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetLithologyMaxRSWC')

DROP FUNCTION dbo.GetLithologyMaxRSWC;

GO

CREATE FUNCTION [dbo].[GetLithologyMaxRSWC] (@MCAuto uniqueidentifier)
-- Function to Get Lithology Max RSWC
RETURNS varchar(50)
AS
BEGIN
     DECLARE @RESULT varchar(50);
     
     SELECT TOP 1  @RESULT = LU_Litho_Dictionary.long_desc
     FROM tblMCoreDescriptions,LU_Litho_Dictionary
     where MCAuto=@MCAuto
     and LU_Litho_Dictionary.litho_id = tblMCoreDescriptions.lithology
     order by Lithology_PC desc     
     
     RETURN(@RESULT);
END
