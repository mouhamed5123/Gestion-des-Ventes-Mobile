#!/bin/bash

# ============================================================
# 🔧 Script automatisé pour créer un APK avec Bubblewrap
# Application : Gestion des Vendeurs Mobiles (GVM)
# ============================================================

set -e

# Couleurs pour l'affichage
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
CYAN='\033[0;36m'
NC='\033[0m' # No Color

echo ""
echo -e "${BLUE}╔════════════════════════════════════════════════════╗${NC}"
echo -e "${BLUE}║  📱 Création APK - Gestion des Vendeurs Mobiles   ║${NC}"
echo -e "${BLUE}║       Utilisant Google Bubblewrap (TWA)            ║${NC}"
echo -e "${BLUE}╚════════════════════════════════════════════════════╝${NC}"
echo ""

# ============================================================
# ÉTAPE 0 : Vérifier les prérequis
# ============================================================
echo -e "${CYAN}📋 Étape 0 : Vérification des prérequis...${NC}"

# Vérifier Node.js
if ! command -v node &> /dev/null; then
    echo -e "${RED}❌ Node.js n'est pas installé !${NC}"
    echo "   Installez-le depuis : https://nodejs.org/"
    exit 1
fi
echo -e "${GREEN}  ✅ Node.js $(node --version)${NC}"

# Vérifier npm
if ! command -v npm &> /dev/null; then
    echo -e "${RED}❌ npm n'est pas installé !${NC}"
    exit 1
fi
echo -e "${GREEN}  ✅ npm $(npm --version)${NC}"

# Vérifier Java
if ! command -v java &> /dev/null; then
    echo -e "${RED}❌ Java n'est pas installé !${NC}"
    echo "   Installez JDK 11+ depuis : https://adoptium.net/"
    exit 1
fi
echo -e "${GREEN}  ✅ Java $(java -version 2>&1 | head -n1)${NC}"

# Vérifier JAVA_HOME
if [ -z "$JAVA_HOME" ]; then
    echo -e "${YELLOW}⚠️  JAVA_HOME n'est pas défini. Tentative de détection automatique...${NC}"
    if [ -f "/usr/libexec/java_home" ]; then
        export JAVA_HOME=$(/usr/libexec/java_home)
    elif [ -d "/usr/lib/jvm/java-11-openjdk-amd64" ]; then
        export JAVA_HOME="/usr/lib/jvm/java-11-openjdk-amd64"
    fi
    if [ -z "$JAVA_HOME" ]; then
        echo -e "${RED}❌ Impossible de détecter JAVA_HOME automatiquement${NC}"
        echo "   Définissez-le manuellement : export JAVA_HOME=/chemin/vers/jdk"
        exit 1
    fi
    echo -e "${GREEN}  ✅ JAVA_HOME détecté : $JAVA_HOME${NC}"
fi

# Vérifier ANDROID_HOME
if [ -z "$ANDROID_HOME" ]; then
    echo -e "${YELLOW}⚠️  ANDROID_HOME n'est pas défini.${NC}"
    # Tentative de détection
    if [ -d "$HOME/Android/Sdk" ]; then
        export ANDROID_HOME="$HOME/Android/Sdk"
    elif [ -d "$HOME/Library/Android/sdk" ]; then
        export ANDROID_HOME="$HOME/Library/Android/sdk"
    elif [ -d "$LOCALAPPDATA/Android/Sdk" ]; then
        export ANDROID_HOME="$LOCALAPPDATA/Android/Sdk"
    fi
    if [ -z "$ANDROID_HOME" ]; then
        echo -e "${YELLOW}⚠️  Android SDK non trouvé. Bubblewrap le téléchargera automatiquement.${NC}"
    else
        echo -e "${GREEN}  ✅ ANDROID_HOME détecté : $ANDROID_HOME${NC}"
    fi
fi

echo ""

# ============================================================
# ÉTAPE 1 : Demander l'URL du site
# ============================================================
echo -e "${CYAN}🌐 Étape 1 : Configuration de l'URL${NC}"
echo ""

if [ -z "$1" ]; then
    echo -e "${YELLOW}Entrez l'URL HTTPS de votre application déployée :${NC}"
    echo -e "${YELLOW}(ex: https://mon-app-gvm.netlify.app)${NC}"
    read -p "> " APP_URL
else
    APP_URL=$1
fi

# Vérifier que l'URL commence par https
if [[ ! "$APP_URL" =~ ^https:// ]]; then
    echo -e "${RED}❌ L'URL doit commencer par https://${NC}"
    echo "   Hébergez d'abord votre app sur Netlify, Vercel, ou Firebase"
    exit 1
fi

# Enlever le slash final si présent
APP_URL=${APP_URL%/}

echo -e "${GREEN}  ✅ URL : $APP_URL${NC}"
echo ""

# Vérifier que le manifest est accessible
echo -e "${CYAN}🔍 Vérification du manifest.json...${NC}"
MANIFEST_URL="${APP_URL}/manifest.json"
HTTP_CODE=$(curl -s -o /dev/null -w "%{http_code}" "$MANIFEST_URL" 2>/dev/null || echo "000")

if [ "$HTTP_CODE" != "200" ]; then
    echo -e "${RED}❌ Le manifest.json n'est pas accessible à : $MANIFEST_URL${NC}"
    echo "   Code HTTP : $HTTP_CODE"
    echo "   Vérifiez que votre site est bien déployé et que le manifest.json existe."
    exit 1
fi
echo -e "${GREEN}  ✅ manifest.json accessible (HTTP $HTTP_CODE)${NC}"
echo ""

# ============================================================
# ÉTAPE 2 : Installer Bubblewrap si nécessaire
# ============================================================
echo -e "${CYAN}📦 Étape 2 : Installation de Bubblewrap...${NC}"

if ! command -v bubblewrap &> /dev/null; then
    echo "   Installation en cours..."
    npm install -g @nicolo-ribaudo/bubblewrap
    echo -e "${GREEN}  ✅ Bubblewrap installé${NC}"
else
    echo -e "${GREEN}  ✅ Bubblewrap déjà installé$(bubblewrap --version 2>/dev/null || echo '')${NC}"
fi
echo ""

# ============================================================
# ÉTAPE 3 : Créer le dossier du projet Android
# ============================================================
echo -e "${CYAN}📁 Étape 3 : Création du projet Android...${NC}"

APK_DIR="gvm-android-apk"

if [ -d "$APK_DIR" ]; then
    echo -e "${YELLOW}   Le dossier '$APK_DIR' existe déjà.${NC}"
    read -p "   Voulez-vous le supprimer et recommencer ? (o/n) : " RESET
    if [ "$RESET" = "o" ] || [ "$RESET" = "O" ]; then
        rm -rf "$APK_DIR"
        echo -e "${GREEN}  ✅ Dossier supprimé${NC}"
    fi
fi

mkdir -p "$APK_DIR"
cd "$APK_DIR"
echo -e "${GREEN}  ✅ Dossier créé : $APK_DIR${NC}"
echo ""

# ============================================================
# ÉTAPE 4 : Initialiser Bubblewrap
# ============================================================
echo -e "${CYAN}🔧 Étape 4 : Initialisation de Bubblewrap...${NC}"
echo ""
echo -e "${YELLOW}📝 Bubblewrap va vous poser des questions.${NC}"
echo -e "${YELLOW}   Voici les réponses recommandées :${NC}"
echo ""
echo -e "   ${BLUE}Package name${NC}     : com.gvm.vendeurs"
echo -e "   ${BLUE}App name${NC}         : Gestion des Vendeurs Mobiles"
echo -e "   ${BLUE}Short name${NC}       : GVM"
echo -e "   ${BLUE}Display mode${NC}     : standalone"
echo -e "   ${BLUE}Start URL${NC}        : /"
echo -e "   ${BLUE}Theme color${NC}      : #1e40af"
echo -e "   ${BLUE}Background color${NC} : #1e40af"
echo ""

bubblewrap init --manifest="$MANIFEST_URL"

echo ""
echo -e "${GREEN}  ✅ Projet initialisé${NC}"
echo ""

# ============================================================
# ÉTAPE 5 : Construire l'APK
# ============================================================
echo -e "${CYAN}🏗️  Étape 5 : Construction de l'APK...${NC}"
echo ""

bubblewrap build

echo ""
echo -e "${GREEN}  ✅ APK construite avec succès !${NC}"
echo ""

# ============================================================
# RÉSULTAT
# ============================================================
echo -e "${BLUE}╔════════════════════════════════════════════════════╗${NC}"
echo -e "${BLUE}║           🎉 APK CRÉÉE AVEC SUCCÈS !              ║${NC}"
echo -e "${BLUE}╚════════════════════════════════════════════════════╝${NC}"
echo ""

if [ -f "app-release-signed.apk" ]; then
    APK_SIZE=$(du -h "app-release-signed.apk" | cut -f1)
    echo -e "${GREEN}📱 Fichier APK : $(pwd)/app-release-signed.apk${NC}"
    echo -e "${GREEN}📦 Taille      : $APK_SIZE${NC}"
    echo ""
    echo -e "${YELLOW}📋 Prochaines étapes :${NC}"
    echo -e "   1. Transférez le fichier APK sur votre téléphone Android"
    echo -e "   2. Ouvrez le fichier et installez l'application"
    echo -e "   3. N'oubliez pas de configurer assetlinks.json"
    echo ""
    echo -e "${CYAN}📤 Pour transférer via ADB :${NC}"
    echo -e "   adb install app-release-signed.apk"
else
    echo -e "${YELLOW}⚠️  Le fichier APK n'a pas été trouvé à l'emplacement attendu.${NC}"
    echo "   Vérifiez les messages d'erreur ci-dessus."
    ls -la *.apk 2>/dev/null || echo "   Aucun fichier APK trouvé."
fi

echo ""
echo -e "${BLUE}============================================================${NC}"
echo -e "${BLUE}   📌 IMPORTANT : Conservez votre keystore en lieu sûr !    ${NC}"
echo -e "${BLUE}   Il sera nécessaire pour les mises à jour futures.        ${NC}"
echo -e "${BLUE}============================================================${NC}"
echo ""
