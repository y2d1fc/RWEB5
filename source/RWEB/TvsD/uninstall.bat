@ECHO OFF
echo Unregistering TimeVsDepth

"%windir%\Microsoft.NET\Framework\v4.0.30319\"regasm /tlb:TimeVsDepth.tlb /unregister TimeVsDepth.dll

