@echo off
setlocal
for /f "delims=" %%i in ('rustc --print sysroot') do set "SYSROOT=%%i"
set "TOOLCHAIN_BIN=%SYSROOT%\bin"
set "RUSTLIB=%SYSROOT%\lib\rustlib\x86_64-pc-windows-gnu"
set "RUSTLIB_BIN=%RUSTLIB%\bin"
set "SELF_LIB=%RUSTLIB%\lib\self-contained"
set "TOOLS_DIR=%~dp0..\target\lld-tools"
if not exist "%TOOLS_DIR%" mkdir "%TOOLS_DIR%"
if not exist "%TOOLS_DIR%\ld.exe" (
  rustc "%~dp0ld_shim.rs" -O -o "%TOOLS_DIR%\ld.exe"
)
set "OUTLOOKWEB_LD_LLD=%RUSTLIB_BIN%\gcc-ld\ld.lld.exe"
set "PATH=%TOOLCHAIN_BIN%;%RUSTLIB_BIN%;%PATH%"
"%RUSTLIB_BIN%\self-contained\x86_64-w64-mingw32-gcc.exe" -B "%TOOLS_DIR%" -B "%SELF_LIB%" -L "%SELF_LIB%" %*
exit /b %ERRORLEVEL%
