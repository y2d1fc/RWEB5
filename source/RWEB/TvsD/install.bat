@ECHO OFF

echo Registering TimeVsDepth

"%windir%\Microsoft.NET\Framework\v4.0.30319\"regasm /tlb:TimeVsDepth.tlb /codebase TimeVsDepth.dll

pause