# 📱 Guide Complet : Créer un APK avec Bubblewrap

## Ce guide vous explique étape par étape comment convertir cette application web en fichier APK Android.

---

## 📋 Prérequis

Avant de commencer, vous devez installer :

### 1. Node.js (version 14 ou supérieure)
- Téléchargez depuis : https://nodejs.org/
- Vérifiez l'installation :
```bash
node --version
npm --version
```

### 2. Java Development Kit (JDK 11 ou supérieur)
- Téléchargez depuis : https://adoptium.net/
- Ou installez via terminal :

**Windows (avec Chocolatey) :**
```bash
choco install temurin11
```

**macOS (avec Homebrew) :**
```bash
brew install --cask temurin11
```

**Linux (Ubuntu/Debian) :**
```bash
sudo apt install openjdk-11-jdk
```

- Vérifiez :
```bash
java -version
```

### 3. Android SDK (Android Studio ou Command Line Tools)

**Option A : Android Studio (Recommandé pour débutants)**
- Téléchargez depuis : https://developer.android.com/studio
- Installez et lancez Android Studio
- Allez dans : Settings → SDK Manager → SDK Platforms
- Installez : Android 13 (API 33) ou supérieur
- Dans SDK Tools, installez : Android SDK Build-Tools

**Option B : Command Line Tools uniquement**
- Téléchargez depuis : https://developer.android.com/studio#command-tools
- Décompressez dans un dossier (ex: ~/android-sdk)

### 4. Configurer les variables d'environnement

**Windows (PowerShell) :**
```powershell
$env:ANDROID_HOME = "$env:LOCALAPPDATA\Android\Sdk"
$env:JAVA_HOME = "C:\Program Files\Eclipse Adoptium\jdk-11.0.xx-hotspot"
```

**macOS / Linux :**
```bash
export ANDROID_HOME=$HOME/Android/Sdk
export JAVA_HOME=$(/usr/libexec/java_home -v 11)
export PATH=$PATH:$ANDROID_HOME/tools:$ANDROID_HOME/platform-tools
```

Ajoutez ces lignes dans votre `~/.bashrc` ou `~/.zshrc` pour les rendre permanentes.

---

## 🚀 Étapes de création de l'APK

### Étape 1 : Héberger votre application web

⚠️ **Important** : Bubblewrap nécessite que votre application soit hébergée sur un serveur HTTPS.

**Options d'hébergement gratuites :**

| Service | URL | Avantage |
|---------|-----|----------|
| **Netlify** | netlify.com | Déploiement automatique |
| **Vercel** | vercel.com | Très rapide |
| **GitHub Pages** | pages.github.com | Gratuit avec GitHub |
| **Firebase Hosting** | firebase.google.com | Google Cloud |

**Exemple avec Netlify :**
```bash
# 1. Construire le projet
npm run build

# 2. Installer Netlify CLI
npm install -g netlify-cli

# 3. Déployer
netlify deploy --prod --dir=dist
```

📝 **Notez l'URL de votre site** (ex: `https://mon-app-gvm.netlify.app`)

---

### Étape 2 : Installer Bubblewrap

```bash
npm install -g @nicolo-ribaudo/bubblewrap
```

Ou la version originale de Google :
```bash
npm install -g @nicolo-ribaudo/nicolo-ribaudo
```

Vérifiez l'installation :
```bash
bubblewrap --version
```

---

### Étape 3 : Initialiser le projet Bubblewrap

```bash
# Créez un nouveau dossier pour le projet APK
mkdir gvm-android
cd gvm-android

# Initialisez avec l'URL de votre manifest.json
bubblewrap init --manifest="https://VOTRE-URL.netlify.app/manifest.json"
```

Bubblewrap vous posera des questions :

| Question | Réponse suggérée |
|----------|-----------------|
| **Domain** | votre-url.netlify.app |
| **Package name** | com.gvm.vendeurs |
| **App name** | Gestion des Vendeurs Mobiles |
| **Short name** | GVM |
| **Display mode** | standalone |
| **Start URL** | / |
| **Theme color** | #1e40af |
| **Background color** | #1e40af |
| **Icon URL** | (sera détecté automatiquement) |
| **Signing key** | Créer une nouvelle clé |

Pour la **clé de signature**, retenez bien :
- **Keystore password** : choisissez un mot de passe sécurisé
- **Key alias** : `gvm-key`
- **Key password** : choisissez un mot de passe sécurisé

⚠️ **IMPORTANT** : Conservez précieusement le fichier keystore et les mots de passe !
Vous en aurez besoin pour les mises à jour futures.

---

### Étape 4 : Construire l'APK

```bash
bubblewrap build
```

Cela va :
1. Télécharger les dépendances Android nécessaires
2. Compiler le projet
3. Signer l'APK

Le fichier APK sera généré : `app-release-signed.apk`

---

### Étape 5 : Configurer Digital Asset Links (Vérification)

Après la construction, Bubblewrap affichera un **SHA-256 fingerprint**.

1. Copiez ce fingerprint
2. Modifiez le fichier `public/.well-known/assetlinks.json`
3. Remplacez `VOTRE_SHA256_FINGERPRINT_ICI` par votre fingerprint
4. Redéployez votre site web

```json
[
  {
    "relation": ["delegate_permission/common.handle_all_urls"],
    "target": {
      "namespace": "android_app",
      "package_name": "com.gvm.vendeurs",
      "sha256_cert_fingerprints": [
        "XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX:XX"
      ]
    }
  }
]
```

Cela permet à Android de vérifier que votre application est bien liée à votre site web.
Sans cette vérification, l'application fonctionnera mais affichera une barre d'adresse en haut.

---

### Étape 6 : Installer l'APK sur votre téléphone

**Méthode 1 : Via USB**
```bash
# Connectez votre téléphone en mode développeur
adb install app-release-signed.apk
```

**Méthode 2 : Transfert direct**
1. Envoyez le fichier `app-release-signed.apk` sur votre téléphone (WhatsApp, Email, Google Drive...)
2. Ouvrez le fichier sur votre téléphone
3. Autorisez l'installation depuis des sources inconnues si demandé
4. Installez l'application

**Méthode 3 : Google Drive**
1. Uploadez le fichier sur Google Drive
2. Ouvrez-le depuis votre téléphone
3. Installez

---

## 🔄 Mettre à jour l'APK

Pour créer une nouvelle version :

```bash
cd gvm-android

# Mettez à jour la version dans twa-manifest.json
# Changez "appVersionCode" et "appVersion"

# Reconstruisez
bubblewrap build
```

---

## 📋 Commandes récapitulatives

```bash
# === PRÉPARATION ===
# 1. Construire l'application web
cd /chemin/vers/votre/projet
npm run build

# 2. Déployer sur un hébergeur HTTPS
netlify deploy --prod --dir=dist

# === CRÉATION APK ===
# 3. Installer Bubblewrap
npm install -g @nicolo-ribaudo/bubblewrap

# 4. Créer le dossier du projet Android
mkdir gvm-android && cd gvm-android

# 5. Initialiser Bubblewrap
bubblewrap init --manifest="https://VOTRE-URL/manifest.json"

# 6. Construire l'APK
bubblewrap build

# 7. Le fichier APK est prêt !
ls -la app-release-signed.apk
```

---

## ❓ Résolution des problèmes courants

### Erreur : "JDK not found"
```bash
# Vérifiez que JAVA_HOME est configuré
echo $JAVA_HOME
# Si vide, configurez-le (voir section Prérequis)
```

### Erreur : "Android SDK not found"
```bash
# Vérifiez que ANDROID_HOME est configuré
echo $ANDROID_HOME
# Installez les SDK tools via Android Studio
```

### Erreur : "Could not download manifest"
- Vérifiez que votre site est bien en ligne et accessible
- Vérifiez que le manifest.json est accessible à l'URL indiquée
- Testez : `curl https://VOTRE-URL/manifest.json`

### L'APK affiche une barre d'adresse
- Le fichier `assetlinks.json` n'est pas correctement configuré
- Vérifiez qu'il est accessible : `https://VOTRE-URL/.well-known/assetlinks.json`
- Vérifiez que le SHA-256 fingerprint est correct

### L'APK ne s'installe pas
- Activez "Sources inconnues" dans les paramètres de sécurité Android
- Vérifiez que l'API level minimum est compatible avec votre téléphone

---

## 📱 Publier sur Google Play Store (Optionnel)

Si vous souhaitez publier sur le Play Store :

1. Créez un compte développeur Google Play (25$ une seule fois)
   - https://play.google.com/console
2. Utilisez l'AAB au lieu de l'APK :
   ```bash
   bubblewrap build --generateAppBundle
   ```
3. Uploadez le fichier `.aab` sur la Console Play
4. Remplissez les informations de l'application
5. Soumettez pour révision

---

## 💡 Conseils

- **Testez d'abord en PWA** avant de créer l'APK
- **Conservez le keystore** en lieu sûr (backup obligatoire)
- **Le manifest.json** doit être parfaitement configuré
- **Les icônes** doivent être de bonne qualité (512x512 minimum)
- **HTTPS est obligatoire** pour Bubblewrap

---

© 2025 - Guide créé pour l'application GVM (Gestion des Vendeurs Mobiles)
