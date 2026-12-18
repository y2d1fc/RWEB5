IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetHours')

DROP FUNCTION dbo.GetHours;

GO

CREATE FUNCTION [dbo].[GetHours](@DateIn datetime, @DateOut datetime)
-- Function to GetHours
RETURNS float
AS
BEGIN

     DECLARE @YEAR float;
     DECLARE @SECOND float;
     DECLARE @RESULT float;

     SET @YEAR = DATEDIFF(YEAR,@DateIn,@DateOut);
     
     IF @YEAR<-1 
         SET @RESULT = -9999
     
     IF @YEAR>-1
         SET @SECOND = DATEDIFF(SECOND,@DateIn,@DateOut);
          
     IF @YEAR>-1
         SET @RESULT = @SECOND / 3600.0;
     
     IF @RESULT IS NOT NULL
         SET @RESULT = CAST(@RESULT AS DECIMAL(8,2))
         
     RETURN(@RESULT);
END