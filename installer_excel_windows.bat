@echo off
chcp 65001 >nul
echo === Installation du complement Excel Gemini IA (Windows 11) ===
echo.
set "TARGET_DIR=%LOCALAPPDATA%\ExcelGeminiIA"
if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"

if not exist "%~dp0manifest.prod.xml" (
  echo ERREUR : manifest.prod.xml introuvable a cote de ce script.
  pause
  exit /b 1
)

copy /Y "%~dp0manifest.prod.xml" "%TARGET_DIR%\manifest.prod.xml" >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "8f3c6a92-4b1e-4d5a-9c7e-2e8b1f4a6d30" /t REG_SZ /d "%TARGET_DIR%\manifest.prod.xml" /f >nul

echo.
echo Installation terminee !
echo 1. Fermez completement Excel s'il est ouvert.
echo 2. Rouvrez Excel : le bouton "Ouvrir Gemini" apparait dans l'onglet Accueil.
echo    (Si besoin : Accueil -> Complements -> Mes complements -> Gemini IA)
echo.
pause
