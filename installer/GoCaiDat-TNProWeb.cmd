@echo off
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{6B1F3C2A-7D4E-4B8F-9A21-5C3E8D7F0A11}" /f >nul 2>&1
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%LOCALAPPDATA%\TNProWeb\manifest.xml" /f >nul 2>&1
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "TNProWeb" /f >nul 2>&1
del /Q "%LOCALAPPDATA%\TNProWeb\manifest.xml" >nul 2>&1
echo Da go TNPro Web. Dong va mo lai Word.
pause
