@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo Spire.Office.EdgeAI Demo - after start, open http://localhost:5080
echo The first request downloads and loads the models; later ones are fast.
echo.

where dotnet >nul 2>nul
if errorlevel 1 (
    echo [ERROR] "dotnet" was not found. Install the .NET 6 SDK first.
    pause
    exit /b 1
)

rem ---- payload shipped next to this script ------------------------------------
rem ai-models\llm is not required: the inference server downloads the GGUF on first start.
if not exist "..\BIN\NET6.0\Spire.Office.EdgeAI.dll" (
    echo [ERROR] ..\BIN\NET6.0\Spire.Office.EdgeAI.dll is missing.
    pause
    exit /b 1
)
if not exist "..\BIN\ServerWorker\win-x64\Spire.Office.EdgeAI.Server.exe" (
    echo [ERROR] ..\BIN\ServerWorker\win-x64 is missing.
    pause
    exit /b 1
)

cd /d "%~dp0EdgeAiDemo.Web"

rem ---- build ------------------------------------------------------------------
rem Debug is the default configuration, and the deploy below targets bin\Debug\net6.0.
rem If the build fails but a previous build exists (e.g. no network for NuGet
rem restore), start that one anyway.
echo Building...
dotnet build
if errorlevel 1 (
    if not exist "bin\Debug\net6.0\EdgeAiDemo.Web.dll" (
        echo [ERROR] Build failed. Check the output above.
        pause
        exit /b 1
    )
    echo [WARN] Build failed, starting the previous build anyway.
)

rem ---- deploy -----------------------------------------------------------------
rem office.settings.json is kept out of the worker folder; it belongs in the bin root.
echo Deploying ServerWorker...
robocopy "..\..\BIN\ServerWorker\win-x64" "bin\Debug\net6.0\ServerWorker\win-x64" /E /XO /XF office.settings.json /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 (
    echo [ERROR] Could not copy ..\..\BIN\ServerWorker\win-x64 to bin\Debug\net6.0\ServerWorker\win-x64.
    pause
    exit /b 1
)
if exist "bin\Debug\net6.0\ServerWorker\win-x64\office.settings.json" del /q "bin\Debug\net6.0\ServerWorker\win-x64\office.settings.json"

rem The bin-root copy is the only settings file the app reads, and it is never regenerated.
copy /y "..\..\BIN\ServerWorker\win-x64\office.settings.json" "bin\Debug\net6.0\office.settings.json" >nul
if errorlevel 1 (
    echo [ERROR] Could not copy office.settings.json to bin\Debug\net6.0.
    pause
    exit /b 1
)

rem ---- run --------------------------------------------------------------------
echo Starting http://localhost:5080 ...
dotnet run --no-build
pause
