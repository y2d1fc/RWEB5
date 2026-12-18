@echo off
set yyyy=
set $tok=1-3
for /f "tokens=1 delims=.:/-, " %%u in ('date /t') do set $d1=%%u
if "%$d1:~0,1%" GTR "9" set $tok=2-4
for /f "tokens=%$tok% delims=.:/-, " %%u in ('date /t') do (
 for /f "skip=1 tokens=2-4 delims=/-,()." %%x in ('echo.^|date') do (
    set %%x=%%u
    set %%y=%%v
    set %%z=%%w
    set $d1=
    set $tok=))
if "%yyyy%"=="" set yyyy=%yy%
if /I %yyyy% LSS 100 set /A yyyy=2000 + 1%yyyy% - 100

set FDate=build %yyyy%-%mm%-%dd%

MD "F:\AutomationBuild\Setup\%FDate%"

svn add "F:\AutomationBuild\Setup\%FDate%"
svn commit -m "Automatic build" "F:\AutomationBuild\Setup\%FDate%"

TortoiseProc.exe /command:update /path:"E:\RWeb Project\AgileRWeb5Code\Updates_11_02_14\RWEB" /notempfile /closeonend:1

"F:\AutomationBuild\automationTools\Autoincrement.vbs"

cd "C:\Program Files\Microsoft Visual Studio\VB98\"
"C:\Program Files\Microsoft Visual Studio\VB98\vb6.exe" /make "E:\RWeb Project\AgileRWeb5Code\Updates_11_02_14\RWEB\geosys.vbp"
"F:\AutomationBuild\automationTools\AutomationHelper.exe" task=vbexe watch="E:\RWeb Project\AgileRWeb5Code\Updates_11_02_14\RWEB\RWEB.EXE" output="F:\R-WEB5 Installer\Source\RWEB5\RWEB.EXE" consolepath="F:\AutomationBuild\SendInstaller.bat" force=True


