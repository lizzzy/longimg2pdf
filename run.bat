@echo off
chcp 65001 >nul
rem ------------------------------------------------------------------
rem longimg2pdf launcher (keep this file ASCII-only for cmd.exe safety)
rem Auto-heal: make sure longimg2pdf.ps1 is saved as UTF-8 WITH BOM,
rem otherwise Windows PowerShell 5.1 mis-parses its Chinese text.
rem ------------------------------------------------------------------
powershell -NoProfile -Command "$f='%~dp0longimg2pdf.ps1'; $b=[IO.File]::ReadAllBytes($f); if($b.Length -lt 3 -or $b[0] -ne 0xEF -or $b[1] -ne 0xBB -or $b[2] -ne 0xBF){ $t=[Text.Encoding]::UTF8.GetString($b); [IO.File]::WriteAllText($f,$t,(New-Object Text.UTF8Encoding $true)); Write-Host '[heal] longimg2pdf.ps1 re-saved as UTF-8 with BOM' -ForegroundColor DarkGray }"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0longimg2pdf.ps1"
if errorlevel 1 pause
