@echo off
REM Publish script for RipDisc C# applications
REM Creates self-contained, compressed single-file executables (no .NET install needed):
REM   RipDisc.exe     - the console app
REM   RipDiscGui.exe  - the Windows app
REM Both are copied into RipDisc\publish\ ready to attach to a GitHub release.

echo Publishing RipDisc...
cd /d "%~dp0"

set PUBLISH_ARGS=-c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true

dotnet publish RipDisc.Cli\RipDisc.Cli.csproj %PUBLISH_ARGS%
if %ERRORLEVEL% NEQ 0 goto failed

dotnet publish RipDisc.WinForms\RipDisc.WinForms.csproj %PUBLISH_ARGS%
if %ERRORLEVEL% NEQ 0 goto failed

if not exist publish mkdir publish
copy /Y RipDisc.Cli\bin\Release\net8.0-windows\win-x64\publish\RipDisc.exe publish\ >nul
if %ERRORLEVEL% NEQ 0 goto failed
copy /Y RipDisc.WinForms\bin\Release\net8.0-windows\win-x64\publish\RipDiscGui.exe publish\ >nul
if %ERRORLEVEL% NEQ 0 goto failed
copy /Y ..\ripdisc-config.sample.json publish\ >nul

echo.
echo Publish successful!
echo   Console app:  RipDisc\publish\RipDisc.exe
echo   Windows app:  RipDisc\publish\RipDiscGui.exe
echo   Sample config: RipDisc\publish\ripdisc-config.sample.json
echo.
echo Copy either .exe anywhere and run it without installing .NET.
echo Put ripdisc-config.json next to it (or in a parent folder) to set tool paths and drives;
echo without one, MakeMKV and HandBrakeCLI are looked for in their usual install folders.
echo.
exit /b 0

:failed
echo.
echo Publish failed!
echo.
exit /b 1
