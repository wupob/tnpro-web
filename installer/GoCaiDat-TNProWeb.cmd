@echo off
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "TNProWeb" /f >nul 2>&1
del /Q "%LOCALAPPDATA%\TNProWeb\manifest.xml" >nul 2>&1
echo Da go TNPro Web. Dong va mo lai Word.
pause
