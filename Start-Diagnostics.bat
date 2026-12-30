@echo off
setlocal EnableExtensions
set "DOCX_SIGN_OFFICE_DIAGNOSTICS=1"
set "VITE_PDF_PREVIEW_DIAGNOSTICS=1"
set "VITE_DISABLE_WORD_PDF_PREVIEW=1"
set "DOCX_SIGN_WORD_COM_HOST=cscript"
set "NPM_CONFIG_OMIT=dev"
call "%~dp0Start.bat"
exit /b %ERRORLEVEL%
