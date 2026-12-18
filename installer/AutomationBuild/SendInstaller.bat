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

md "F:\AutomationBuild\Setup\%FDate%\"
copy /Y "F:\R-WEB5 Installer\R-WEB5\Product Configuration\Release 5.13\DiskImages\DISK1\RWeb Installer.exe" "F:\AutomationBuild\Setup\%FDate%\"
svn commit -m "Automatic build" "F:\AutomationBuild\Setup\%FDate%"

svn add "F:\AutomationBuild\Setup\%FDate%\RWeb Installer.exe"
svn commit -m "Automatic build" "F:\AutomationBuild\Setup\%FDate%"


"F:\AutomationBuild\automationTools\sendemail.exe" "RWEB %yyyy%-%mm%-%dd%" "F:\AutomationBuild\Setup\%FDate%" "https://rwebdev/svn/RWEB/RWeb/trunk/installer/AutomationBuild/Setup/%FDate%"

pause