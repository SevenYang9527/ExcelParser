@echo off
setlocal
set "parser=%~dp0net8.0\ExcelParser.exe"
if exist "%parser%" goto run

set "packagedParser=%~dp0ExcelParser-win32-x64\ExcelParser.exe"
if exist "%packagedParser%" (
    set "parser=%packagedParser%"
    goto run
)

set "project=%~dp0..\..\ExcelParser.csproj"
if not exist "%project%" goto missing
set "dotnet=%ProgramFiles%\dotnet\dotnet.exe"
if not exist "%dotnet%" set "dotnet=dotnet.exe"
"%dotnet%" build "%project%" --configuration Debug --nologo
if errorlevel 1 goto build_failed
if not exist "%parser%" goto missing

:run
"%parser%"
set "result=%errorlevel%"
pause
exit /b %result%

:build_failed
echo Build failed. Check that the .NET SDK is installed and review the build output above.
pause
exit /b 1

:missing
echo ExcelParser.exe was not found.
pause
exit /b 1
