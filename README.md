# Gemini IA pour Excel (Complément Office personnel)

Complément Office (*Task Pane Add-in*) pour **Microsoft Excel** qui affiche un panneau latéral de chat propulsé par **Gemini**, capable de lire et de modifier le classeur ouvert (avec confirmation obligatoire avant toute écriture).

---

## Fonctionnalités

- **Panneau latéral de chat** dans Excel (historique, rendu Markdown avec tableaux/listes/code, `Entrée` pour envoyer, `Maj+Entrée` pour saut de ligne, bouton *Nouvelle conversation*).
- **Changement d’API à la volée** depuis l’écran *Réglages* (derrière l’interface `LlmClient`) :
  - **Vertex AI (Compte de service GCP)** — même API que vos projets *Clasp Folders* (`europe-west1-aiplatform.googleapis.com`), avec signature JWT RS256 directement en WebCrypto dans le navigateur (zéro backend).
  - **Google AI Studio (`@google/genai`)** — clé API Gemini classique (à créer sur un projet avec facturation activée).
- **Coffre chiffré local (AES-256-GCM + PBKDF2)** : vos clés ne sont **jamais** stockées dans le fichier `.xlsx` ni dans le dépôt Git. Elles peuvent être chiffrées localement par un mot de passe maître, avec verrouillage et effacement en un clic.
- **8 outils Excel Office.js** :
  - Lecture (sans confirmation) : `lister_feuilles`, `lire_selection`, `lire_plage`, `lire_plage_utilisee` (plafond de 5 000 cellules).
  - Écriture (avec carte de confirmation et alerte d’écrasement) : `ecrire_plage`, `creer_feuille`, `formater_plage`, `creer_tableau`.
- **Sécurité agent** : maximum 15 appels d’outils par message, historique des appels repliable, refus d’écriture renvoyé proprement au modèle.

---

## Développement local (Windows 11)

```powershell
npm install
npm run test       # Tests unitaires (coffre AES-GCM, Markdown, boucle agent, normalisation)
npm run typecheck  # Vérification TypeScript
npm run lint       # ESLint Office Add-ins
npm run build      # Build de production dans dist/
npm start          # Lance le serveur HTTPS https://localhost:3000 et ouvre Excel avec le complément
```

---

## Déploiement permanent sur GitHub Pages (sans serveur local)

Pour utiliser le plugin au quotidien sur votre PC perso (et votre PC pro) sans avoir à lancer `npm start` :

1. Créez un dépôt GitHub (ex. `ExcelGeminiIA`) et poussez ce projet (aucun secret n’y figure : `.env` et clés sont exclus par `.gitignore`).
2. Activez **GitHub Pages** sur le dépôt (branche `gh-pages` ou workflow GitHub Actions publiant le dossier `dist/`).
3. Dans [manifest.prod.xml](manifest.prod.xml) et [webpack.config.js](webpack.config.js), remplacez `https://VOTRE-COMPTE.github.io/ExcelGeminiIA/` par votre URL GitHub Pages réelle.
4. Lancez `npm run build` et publiez le contenu de `dist/` sur GitHub Pages.

---

## Installation persistante sur Excel Windows 11 (PC perso & PC pro)

Sur **Excel Windows 11 Desktop**, le chargement permanent d’un complément personnel passe par un **Catalogue de compléments approuvés** (manipulation à faire une seule fois par PC) :

1. Créez un dossier local, par exemple `C:\ExcelAddins`, et copiez-y **`manifest.prod.xml`**.
2. Partagez ce dossier sur le réseau local :
   - Clic droit sur `C:\ExcelAddins` → *Propriétés* → onglet *Partage* → *Partage avancé…* → cochez *Partager ce dossier* (nom du partage : `ExcelAddins`).
   - Notez le chemin réseau affiché, par exemple `\\localhost\ExcelAddins` ou `\\NOM-DE-VOTRE-PC\ExcelAddins`.
3. Déclarez ce partage dans Excel :
   - Ouvrez Excel → **Fichier → Options → Centre de gestion de la confidentialité → Paramètres du Centre de gestion de la confidentialité → Catalogues de compléments approuvés**.
   - Dans *URL du catalogue*, saisissez `\\NOM-DE-VOTRE-PC\ExcelAddins` → cliquez sur **Ajouter un catalogue**.
   - Cochez la case **Afficher dans le menu** → validez par **OK**, puis **redémarrez Excel**.
4. Activez le complément :
   - Dans Excel, allez dans **Accueil → Compléments → Autres compléments → Dossier partagé** → sélectionnez **Gemini IA** → **Ajouter**.
   - Le bouton **Gemini IA** apparaît dans l’onglet **Accueil** du ruban.

### Garder l’icône automatiquement sur chaque ouverture
- **Sur un classeur existant** (ex. votre fichier de comptes perso) : enregistrez le classeur une fois après avoir activé le complément — le bouton **Gemini IA** réapparaîtra automatiquement à chaque réouverture.
- **Sur tout nouveau classeur vierge** : ouvrez un classeur vierge, activez **Gemini IA**, puis enregistrez-le comme modèle Excel (`Classeur.xltx`) dans `%APPDATA%\Microsoft\Excel\XLSTART\`.

### Chargement sur Excel Web / Mac (optionnel)
- **Excel Web** : *Accueil → Compléments → Autres compléments → Charger mon complément* → sélectionnez `manifest.prod.xml`.
- **Excel Mac** : copiez `manifest.prod.xml` dans `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` puis redémarrez Excel.

---

## Configuration des clés & Sécurité

1. Cliquez sur **Gemini IA** dans le ruban, puis sur **Réglages**.
2. Choisissez votre fournisseur :
   - **Vertex AI** : collez le JSON du compte de service GCP (récupéré depuis votre coffre-fort GCP Secret Manager) et cliquez sur *Extraire*.
   - **Google AI Studio** : collez votre `GEMINI_API_KEY` (projet avec facturation activée).
3. Saisissez un **mot de passe maître** (recommandé) pour chiffrer les identifiants en local en **AES-256-GCM**.
4. Cliquez sur **Enregistrer**, puis sur **Tester la connexion**.

> **Confidentialité** : aucune clé n’est stockée dans vos fichiers `.xlsx`. Si un fichier Excel est volé ou partagé, il ne contient aucun accès à votre API. Pour protéger le contenu financier du `.xlsx` lui-même, utilisez le chiffrement natif Excel (*Fichier → Informations → Protéger le classeur → Chiffrer avec mot de passe*).
