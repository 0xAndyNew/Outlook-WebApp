@echo off
setlocal
for /f "delims=" %%i in ('rustc --print sysroot') do set "SYSROOT=%%i"
set "TOOLCHAIN_BIN=%SYSROOT%\bin"
set "RUSTLIB_BIN=%SYSROOT%\lib\rustlib\x86_64-pc-windows-gnu\bin"
set "TOOLS_DIR=%~dp0..\target\lld-tools"
if not exist "%TOOLS_DIR%" mkdir "%TOOLS_DIR%"
if not exist "%TOOLS_DIR%\llvm-dlltool.exe" copy /y "%RUSTLIB_BIN%\llvm-ar.exe" "%TOOLS_DIR%\llvm-dlltool.exe" >nul
set "PATH=%TOOLCHAIN_BIN%;%RUSTLIB_BIN%;%PATH%"
"%TOOLS_DIR%\llvm-dlltool.exe" %*
exit /b %ERRORLEVEL%
