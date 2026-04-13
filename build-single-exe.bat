@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
pushd "%SCRIPT_DIR%" >nul

set "PROJECT=PpsxToPptx\PpsxToPptx.csproj"
set "OUTPUT=dist\single-file\win-x64"

echo Publishing single-file executable for win-x64...
dotnet publish "%PROJECT%" -c Release -r win-x64 --self-contained true /p:PublishSingleFile=true /p:IncludeNativeLibrariesForSelfExtract=true /p:EnableCompressionInSingleFile=true -o "%OUTPUT%"
if errorlevel 1 (
    echo.
    echo Build failed.
    popd >nul
    exit /b 1
)

echo.
echo Done: "%OUTPUT%\PpsxToPptx.exe"
popd >nul

endlocal
