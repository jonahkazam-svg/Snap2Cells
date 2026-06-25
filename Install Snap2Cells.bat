@echo off
title Snap2Cells Installer
echo(
echo  ============================================
echo   Snap2Cells installer
echo  ============================================
echo(
echo  IMPORTANT: close ALL Excel windows first.
echo  (Excel will open and close a couple of times by itself - that's normal.)
echo(
pause
echo(
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build-addin.ps1"
echo(
echo  ------------------------------------------------
echo  If you see "DONE" above: open Excel, find the
echo  "Snap2Cells" tab, select a pasted screenshot,
echo  and click "Picture to Table".
echo  ------------------------------------------------
echo(
pause
