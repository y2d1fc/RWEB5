IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetDisplayRec')

DROP FUNCTION dbo.GetDisplayRec;

GO

CREATE FUNCTION [dbo].[GetDisplayRec](@Recovery_Length float)
-- Function to Get DisplayRec
RETURNS varchar(10)
AS
BEGIN

     DECLARE @RESULT varchar(10);
     
     If  @Recovery_Length>0
         SET @RESULT = 'True';
         
     If  @Recovery_Length<=0
         SET @RESULT = 'False';
     
     RETURN(@RESULT);
END