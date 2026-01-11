@echo off

:: Get the root directory of the batch script
set "root=%~dp0\"

:: Define the subdirectory within the root
set "scriptDirectory=%root%scripts\"

:: Execute the PowerShell script to obtain template selection
PowerShell.exe -ExecutionPolicy Bypass -File "%scriptDirectory%word-replacer.ps1" "%root%"

:: Pause to keep the command window open for viewing results
pause