@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"

echo ==========================================
echo   QLab Pro - Build Setup ^& Portable
echo ==========================================

set "MSBUILD="
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if exist "%VSWHERE%" (
    for /f "usebackq delims=" %%i in (`"%VSWHERE%" -latest -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do (
        set "MSBUILD=%%i"
    )
)
if not defined MSBUILD (
    for %%p in (
        "%ProgramFiles%\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe"
        "%ProgramFiles%\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe"
        "%ProgramFiles%\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe"
        "%ProgramFiles%\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
        "%ProgramFiles(x86)%\Microsoft Visual Studio\2019\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
    ) do (
        if exist %%p set "MSBUILD=%%~p"
    )
)
if not defined MSBUILD (
    echo [LOI] Khong tim thay MSBuild.exe! Vui long cai Visual Studio hoac Build Tools.
    pause
    exit /b 1
)
echo [OK] MSBuild: "%MSBUILD%"

set "NUGET=nuget.exe"
where nuget.exe >nul 2>&1
if errorlevel 1 (
    if not exist ".tools\nuget.exe" (
        echo [INFO] Dang tai nuget.exe...
        mkdir ".tools" 2>nul
        powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://dist.nuget.org/win-x86-commandline/latest/nuget.exe' -OutFile '.tools\nuget.exe'"
    )
    set "NUGET=.tools\nuget.exe"
)

echo [1/4] Restore NuGet packages...
"%NUGET%" restore "QLKSK\QLKhamsuckhoe.csproj" -PackagesDirectory packages
if errorlevel 1 (
    echo [LOI] Restore NuGet that bai!
    pause
    exit /b 1
)

echo [2/4] Clean ^& Build Release...
if exist "QLKSK\bin" rmdir /s /q "QLKSK\bin"
if exist "QLKSK\obj" rmdir /s /q "QLKSK\obj"
"%MSBUILD%" "QLKSK\QLKhamsuckhoe.csproj" /p:Configuration=Release /p:Platform=AnyCPU
if errorlevel 1 (
    echo [LOI] Build that bai!
    pause
    exit /b 1
)

echo [3/4] Dong goi Portable ZIP...
if not exist "dist" mkdir "dist"
del /q "QLKSK\bin\Release\*.pdb" 2>nul
del /q "QLKSK\bin\Release\*.mdb" 2>nul
del /q "QLKSK\bin\Release\*.accdb" 2>nul

powershell -NoProfile -Command "Compress-Archive -Path 'QLKSK\bin\Release\*' -DestinationPath 'dist\QLabPro-Portable.zip' -Force"

echo [4/4] Tao file cai dat Inno Setup...
set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ISCC%" (
    "%ISCC%" "QLKSK\installer.iss"
) else (
    echo [CANH BAO] Chua cai Inno Setup 6 tai "%ISCC%" - bo qua tao file Setup.exe.
)

echo.
echo ==========================================
echo   HOAN TAT! Kiem tra thu muc dist\
echo ==========================================
dir /b dist
pause
