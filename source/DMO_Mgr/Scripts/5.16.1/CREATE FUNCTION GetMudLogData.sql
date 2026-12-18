IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetMudLogData')

DROP FUNCTION dbo.GetMudLogData;

GO

CREATE FUNCTION [dbo].[GetMudLogData] (@HOLEID uniqueidentifier, @MDEPTH float,@SEQ int)
-- Function to Get Mud Data
RETURNS float
AS
BEGIN
     DECLARE @DEPTHMD float;
     DECLARE @RESULT float;
     
     SELECT @DEPTHMD = MAX(tblMLData.DepthMD) from tblMLData 
     WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD<= @MDEPTH
     
     if @SEQ=1
         SELECT @RESULT = tblMLData.ROP  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     if @SEQ=2
         SELECT @RESULT = tblMLData.WOB  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     if @SEQ=3
         SELECT @RESULT = tblMLData.SPP  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     if @SEQ=4
         SELECT @RESULT = tblMLData.RPM  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     if @SEQ=5
         SELECT @RESULT = tblMLData.Torque  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     if @SEQ=6
         SELECT @RESULT = tblMLData.FlowRate  from tblMLData 
         WHERE tblMLData.HoleID = @HOLEID and tblMLData.DepthMD = @DEPTHMD
     
     RETURN(@RESULT);
END