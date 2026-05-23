@echo off
cls
@echo Checking email@mycompany.com for PDF files...

CALL cscript "%~dp0\Remove_PDF_Api.nfe.vbs"
