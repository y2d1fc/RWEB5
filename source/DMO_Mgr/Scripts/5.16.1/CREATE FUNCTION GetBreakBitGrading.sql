IF EXISTS(SELECT name FROM sys.objects WHERE name = N'GetBreakBitGrading')

DROP FUNCTION dbo.GetBreakBitGrading;

GO

CREATE FUNCTION [dbo].[GetBreakBitGrading] (@CONTENT varchar(50),@SEQ int)
-- Function to Break @CONTENT , split into 
RETURNS varchar(50)
AS
BEGIN
     DECLARE @GetBreakBitGrade varchar(50);
     DECLARE @Break1 varchar(20);
     DECLARE @Break2 varchar(20);
     DECLARE @Break3 varchar(20);
     DECLARE @Break4 varchar(20);
     DECLARE @Break5 varchar(20);
     DECLARE @Break6 varchar(20);
     DECLARE @Break7 varchar(20);
     DECLARE @Break8 varchar(20);
     DECLARE @Pos1 int;
     DECLARE @Pos2 int;
     DECLARE @Pos3 int;
     DECLARE @Pos4 int;
     DECLARE @Pos5 int;
     DECLARE @Pos6 int;
     DECLARE @Pos7 int;
     DECLARE @Pos8 int;
     SET @GetBreakBitGrade = ' ';
     
     SET @Pos1=CHARINDEX('-', @CONTENT);
     if  @Pos1=0
         SET @Pos1=len(@CONTENT)+1;     
     SET @Pos2=CHARINDEX('-', @CONTENT,@Pos1+1);

     SET @Pos3=CHARINDEX('-', @CONTENT,@Pos2+1);
     SET @Pos4=CHARINDEX('-', @CONTENT,@Pos3+1);
     SET @Pos5=CHARINDEX('-', @CONTENT,@Pos4+1);
     SET @Pos6=CHARINDEX('-', @CONTENT,@Pos5+1);
     SET @Pos7=CHARINDEX('-', @CONTENT,@Pos6+1);
     SET @Pos8=CHARINDEX('-', @CONTENT,@Pos7+1);
     
     SET @Break1 = '';
     SET @Break2 = '';
     SET @Break3 = '';
     SET @Break4 = '';
     SET @Break5 = '';
     SET @Break6 = '';
     SET @Break7 = '';
     SET @Break8 = '';
     
     if @Pos1>0 
	     SET @Break1 = SUBSTRING(@CONTENT,1,@Pos1-1);
     if @Pos2>0 
		SET @Break2 = SUBSTRING(@CONTENT,@Pos1+1,@Pos2-@Pos1-1);
     if @Pos3>0 
		SET @Break3 = SUBSTRING(@CONTENT,@Pos2+1,@Pos3-@Pos2-1);
     if @Pos4>0 
	    SET @Break4 = SUBSTRING(@CONTENT,@Pos3+1,@Pos4-@Pos3-1);
     if @Pos5>0 
		SET @Break5 = SUBSTRING(@CONTENT,@Pos4+1,@Pos5-@Pos4-1);
     if @Pos6>0 
		SET @Break6 = SUBSTRING(@CONTENT,@Pos5+1,@Pos6-@Pos5-1);
     if @Pos7>0 
		SET @Break7 = SUBSTRING(@CONTENT,@Pos6+1,@Pos7-@Pos6-1);
     if @Pos8>0 
		SET @Break8 = SUBSTRING(@CONTENT,@Pos7+1,@Pos8-@Pos7-1);
	 else
		 if @Pos8=0 
			SET @Break8 = SUBSTRING(@CONTENT,@Pos7+1,len(@CONTENT)-@Pos7);
     
     IF (@SEQ = 1)
        SET @GetBreakBitGrade = @Break1;
     IF (@SEQ = 2)
        SET @GetBreakBitGrade = @Break2;
     IF (@SEQ = 3)
        SET @GetBreakBitGrade = @Break3;
     IF (@SEQ = 4)
        SET @GetBreakBitGrade = @Break4;
     IF (@SEQ = 5)
        SET @GetBreakBitGrade = @Break5;
     IF (@SEQ = 6)
        SET @GetBreakBitGrade = @Break6;
     IF (@SEQ = 7)
        SET @GetBreakBitGrade = @Break7;
     IF (@SEQ = 8)
        SET @GetBreakBitGrade = @Break8;
     
     RETURN(@GetBreakBitGrade);
END
