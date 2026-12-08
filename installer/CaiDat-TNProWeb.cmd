@echo off
chcp 65001 >nul
echo ==== Cai dat TNPro Web cho Word ====
set "DEST=%LOCALAPPDATA%\TNProWeb"
if not exist "%DEST%" mkdir "%DEST%"
copy /Y "%~dp0manifest.xml" "%DEST%\manifest.xml" >nul
if errorlevel 1 (
  echo Khong chep duoc manifest.xml. Hay giai nen thu muc truoc khi chay.
  pause
  exit /b 1
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "TNProWeb" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
echo.
echo Da cai xong. Hay DONG HET Word roi mo lai: tren ribbon se co tab TNPro.
echo (Lan dau co the Word hoi cho phep add-in: chon Tin cay / Trust.)
pause
