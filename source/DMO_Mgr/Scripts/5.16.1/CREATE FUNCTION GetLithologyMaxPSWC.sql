IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetLithologyMaxPSWC')

DROP FUNCTION dbo.GetLithologyMaxPSWC;

GO

CREATE FUNCTION [dbo].[GetLithologyMaxPSWC] (@SWCAuto uniqueidentifier)
-- Function to Get Lithology Max PSWC
RETURNS varchar(50)
AS
BEGIN
     DECLARE @RESULT varchar(50);
     
     SELECT TOP 1  @RESULT = LU_Litho_Dictionary.long_desc
     FROM SWC_Descriptions_Table,LU_Litho_Dictionary
     where SWCAuto=@SWCAuto
     and LU_Litho_Dictionary.litho_id = SWC_Descriptions_Table.lithology
     order by Lithology_PC desc     
     
     RETURN(@RESULT);
END