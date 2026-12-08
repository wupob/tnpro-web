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
set "UNC=\\localhost\%DEST::=$%"
set "CAT=HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{6B1F3C2A-7D4E-4B8F-9A21-5C3E8D7F0A11}"
reg add "%CAT%" /v Id /t REG_SZ /d "{6B1F3C2A-7D4E-4B8F-9A21-5C3E8D7F0A11}" /f >nul
reg add "%CAT%" /v Url /t REG_SZ /d "%UNC%" /f >nul
reg add "%CAT%" /v Flags /t REG_DWORD /d 1 /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%DEST%\manifest.xml" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
echo.
echo Da cai xong. Dong het Word roi mo lai.
echo Neu chua thay tab TNPro: Chen ^> Phan bo tro ^> Phan bo tro cua toi ^> THU MUC DUNG CHUNG ^> TNPro Web ^> Them.
echo (Lan dau co the Word hoi cho phep add-in: chon Tin cay / Trust.)
pause
