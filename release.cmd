@echo off
rem =====================================================================
rem  release.cmd - baut Bibliothek, NuGet-Paket und Demo und erstellt
rem  daraus ein GitHub-Release.
rem
rem  Aufruf:   release.cmd 1.0.0
rem  Benoetigt: .NET 10 SDK, GitHub-CLI (gh), angemeldet mit "gh auth login"
rem =====================================================================
setlocal
if "%~1"=="" (
    echo Aufruf: release.cmd ^<Version^>   z. B. release.cmd 1.0.0
    exit /b 1
)
set VERSION=%~1
set OUT=artifacts
set LIB=%OUT%\VornamenGender-%VERSION%-lib
set DEMO=%OUT%\VornamenGender-%VERSION%-demo-win-x64

cd /d "%~dp0"
if exist %OUT% rmdir /s /q %OUT%

echo === Bibliothek bauen und NuGet-Paket erzeugen ===
dotnet pack src\VornamenGender -c Release -p:Version=%VERSION% -o %OUT% || exit /b 1

echo === Bibliothek zusammenstellen ===
mkdir %LIB%
copy src\VornamenGender\bin\Release\net10.0\VornamenGender.dll %LIB% >nul || exit /b 1
copy src\VornamenGender\bin\Release\net10.0\VornamenGender.xml %LIB% >nul
copy LICENSE %LIB% >nul
copy LICENSE-DATA %LIB% >nul
copy README.md %LIB% >nul

echo === Demo veroeffentlichen (eine .exe, benoetigt .NET 10 Runtime) ===
dotnet publish samples\VornamenGender.Demo -c Release -r win-x64 --self-contained false ^
    -p:PublishSingleFile=true -p:Version=%VERSION% -o %DEMO% || exit /b 1
del /q %DEMO%\*.pdb 2>nul
copy LICENSE %DEMO% >nul
copy LICENSE-DATA %DEMO% >nul

echo === ZIP-Dateien erzeugen ===
powershell -NoProfile -Command "Compress-Archive -Path '%LIB%\*' -DestinationPath '%LIB%.zip' -Force" || exit /b 1
powershell -NoProfile -Command "Compress-Archive -Path '%DEMO%\*' -DestinationPath '%DEMO%.zip' -Force" || exit /b 1

echo === GitHub-Release v%VERSION% erstellen ===
gh release create v%VERSION% ^
    "%LIB%.zip" ^
    "%DEMO%.zip" ^
    "%OUT%\VornamenGender.%VERSION%.nupkg" ^
    --title "VornamenGender %VERSION%" ^
    --notes "Bibliothek (DLL fuer .NET 10), NuGet-Paket und Demo-Programm fuer Windows x64 (benoetigt die .NET 10 Runtime). Quellcode: siehe unten. Lizenz: Code LGPL-2.1-or-later, Namensdaten GFDL-1.2-or-later." ^
    || exit /b 1

echo.
echo Fertig: Release v%VERSION% ist auf GitHub.
