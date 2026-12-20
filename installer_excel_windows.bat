@echo off
chcp 65001 >nul
echo === Installation du complement Excel Gemini IA (Windows 11) ===
echo.

set "ADDIN_DIR=C:\ExcelAddins"
set "CATALOG_ID={8f3c6a92-4b1e-4d5a-9c7e-2e8b1f4a6d30}"
set "ADDIN_ID=8f3c6a92-4b1e-4d5a-9c7e-2e8b1f4a6d30"

if not exist "%~dp0manifest.prod.xml" (
  echo ERREUR : manifest.prod.xml introuvable a cote de ce script.
  pause
  exit /b 1
)

if not exist "%ADDIN_DIR%" mkdir "%ADDIN_DIR%"
copy /Y "%~dp0manifest.prod.xml" "%ADDIN_DIR%\manifest.prod.xml" >nul

rem 1. Enregistrement Developer (permet d'ouvrir Ouvrir_Gemini_IA.xlsx directement)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%ADDIN_ID%" /t REG_SZ /d "%ADDIN_DIR%\manifest.prod.xml" /f >nul

rem 2. Partage reseau local + Catalogue de complements approuves (pour TOUS vos fichiers Excel existants)
net share ExcelAddins /delete >nul 2>&1
net share ExcelAddins="%ADDIN_DIR%" /GRANT:Everyone,READ >nul 2>&1
if %errorlevel% neq 0 (
  echo [INFO] Pour creer le dossier partage automatiquement, faites :
  echo        Clic droit sur installer_excel_windows.bat -^> Executer en tant qu'administrateur.
  echo.
) else (
  echo [OK] Partage reseau \\%COMPUTERNAME%\ExcelAddins cree.
)

reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\%CATALOG_ID%" /v "Id" /t REG_SZ /d "%CATALOG_ID%" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\%CATALOG_ID%" /v "Url" /t REG_SZ /d "\\%COMPUTERNAME%\ExcelAddins" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\%CATALOG_ID%" /v "Flags" /t REG_DWORD /d 1 /f >nul
echo [OK] Catalogue de complements approuves ajoute dans Excel.

echo.
echo === ETAPES SUIVANTES ===
echo 1. Fermez completement Excel s'il est ouvert, puis rouvrez Excel.
echo 2. Sur n'importe quel fichier Excel :
echo    Accueil -^> Complements -^> Autres complements -^> onglet "Dossier partage" -^> "Gemini IA" -^> Ajouter.
echo 3. Enregistrez votre classeur : le bouton "Ouvrir Gemini" y restera definitivement !
echo    (Vous pouvez aussi double-cliquer sur Ouvrir_Gemini_IA.xlsx pour ouvrir directement Gemini IA.)
echo.
pause
