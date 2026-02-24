@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo.
echo ╔════════════════════════════════════════════════════╗
echo ║  📱 Creation APK - Gestion des Vendeurs Mobiles   ║
echo ║       Utilisant Google Bubblewrap (TWA)            ║
echo ╚════════════════════════════════════════════════════╝
echo.

REM ============================================================
REM ETAPE 0 : Verifier les prerequis
REM ============================================================
echo [*] Etape 0 : Verification des prerequis...

where node >nul 2>nul
if %ERRORLEVEL% neq 0 (
    echo [X] Node.js n'est pas installe !
    echo     Installez-le depuis : https://nodejs.org/
    pause
    exit /b 1
)
for /f "tokens=*" %%i in ('node --version') do echo   [OK] Node.js %%i

where java >nul 2>nul
if %ERRORLEVEL% neq 0 (
    echo [X] Java n'est pas installe !
    echo     Installez JDK 11+ depuis : https://adoptium.net/
    pause
    exit /b 1
)
echo   [OK] Java installe

if "%JAVA_HOME%"=="" (
    echo [!] JAVA_HOME n'est pas defini.
    echo     Definissez-le : set JAVA_HOME=C:\Program Files\Eclipse Adoptium\jdk-11...
)

echo.

REM ============================================================
REM ETAPE 1 : Demander l'URL
REM ============================================================
echo [*] Etape 1 : Configuration
echo.

if "%1"=="" (
    echo Entrez l'URL HTTPS de votre application deployee :
    echo (ex: https://mon-app-gvm.netlify.app)
    set /p APP_URL="> "
) else (
    set APP_URL=%1
)

echo   [OK] URL : %APP_URL%
echo.

REM ============================================================
REM ETAPE 2 : Installer Bubblewrap
REM ============================================================
echo [*] Etape 2 : Installation de Bubblewrap...

where bubblewrap >nul 2>nul
if %ERRORLEVEL% neq 0 (
    echo   Installation en cours...
    npm install -g @nicolo-ribaudo/bubblewrap
    echo   [OK] Bubblewrap installe
) else (
    echo   [OK] Bubblewrap deja installe
)
echo.

REM ============================================================
REM ETAPE 3 : Creer le dossier
REM ============================================================
echo [*] Etape 3 : Creation du projet Android...

set APK_DIR=gvm-android-apk

if exist "%APK_DIR%" (
    echo   Le dossier '%APK_DIR%' existe deja.
    set /p RESET="  Voulez-vous le supprimer et recommencer ? (o/n) : "
    if /i "!RESET!"=="o" (
        rmdir /s /q "%APK_DIR%"
        echo   [OK] Dossier supprime
    )
)

if not exist "%APK_DIR%" mkdir "%APK_DIR%"
cd "%APK_DIR%"
echo   [OK] Dossier cree : %APK_DIR%
echo.

REM ============================================================
REM ETAPE 4 : Initialiser Bubblewrap
REM ============================================================
echo [*] Etape 4 : Initialisation de Bubblewrap...
echo.
echo   Reponses recommandees :
echo     Package name     : com.gvm.vendeurs
echo     App name         : Gestion des Vendeurs Mobiles
echo     Short name       : GVM
echo     Display mode     : standalone
echo.

bubblewrap init --manifest="%APP_URL%/manifest.json"

echo.
echo   [OK] Projet initialise
echo.

REM ============================================================
REM ETAPE 5 : Construire l'APK
REM ============================================================
echo [*] Etape 5 : Construction de l'APK...
echo.

bubblewrap build

echo.

REM ============================================================
REM RESULTAT
REM ============================================================
echo ╔════════════════════════════════════════════════════╗
echo ║           APK CREEE AVEC SUCCES !                 ║
echo ╚════════════════════════════════════════════════════╝
echo.

if exist "app-release-signed.apk" (
    echo   Fichier APK : %CD%\app-release-signed.apk
    echo.
    echo   Prochaines etapes :
    echo     1. Transferez le fichier APK sur votre telephone Android
    echo     2. Ouvrez le fichier et installez l'application
    echo     3. Configurez assetlinks.json sur votre serveur
) else (
    echo   [!] Le fichier APK n'a pas ete trouve.
    echo       Verifiez les messages d'erreur ci-dessus.
)

echo.
echo   IMPORTANT : Conservez votre keystore en lieu sur !
echo.

pause
