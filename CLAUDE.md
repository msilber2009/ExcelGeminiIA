# Projet : Gemini dans Excel (complément perso)

## Objectif

Construire un complément Office (Office Add-in) personnel pour Excel.
Il affiche un panneau latéral de chat. Ce chat appelle un modèle Gemini.
Le modèle peut lire et modifier le classeur ouvert, sur le modèle de Claude dans Excel.

Usage : gestion de mes comptes personnels (budget, suivi des dépenses, catégorisation, synthèses).
Utilisateur unique : moi. Pas de publication sur le Store Microsoft.

## Stack imposée

- Générateur : `npx --package yo --package generator-office -- yo office`
  - Type : Office Add-in Task Pane project
  - Langage : TypeScript
  - Application : Excel
- Manifeste : add-in only XML manifest (le plus simple à charger à la main sur Windows, Mac et Excel web).
- API Excel : Office.js (`Excel.run`, `context.workbook`, `range.values`, `range.formulas`, `range.load`, `context.sync`).
- Modèle : SDK officiel `@google/genai`, appelé depuis le navigateur du panneau.
- Modèle par défaut : le dernier modèle « Flash » stable de Gemini. Vérifie le nom exact dans la doc Google (https://ai.google.dev/gemini-api/docs/models) au moment du développement. Le nom du modèle doit être un réglage modifiable dans le panneau.
- Pas de framework lourd. HTML, CSS et TypeScript simples. Fluent UI seulement si le générateur l'ajoute déjà.

## Architecture

### 1. Panneau de chat
- Zone d'historique (messages utilisateur, réponses du modèle, actions faites dans Excel).
- Champ de saisie et bouton Envoyer (Entrée envoie, Maj+Entrée fait un retour à la ligne).
- Bouton « Nouvelle conversation » qui vide l'historique.
- Écran Réglages : clé API Gemini, nom du modèle, niveau de réflexion si le modèle le permet.
- Rendu Markdown simple des réponses (gras, listes, tableaux, code).

### 2. Boucle agent (function calling)
- Déclarer les outils ci-dessous à Gemini avec des schémas JSON stricts.
- Boucle : envoyer le message → si Gemini demande un outil, l'exécuter dans Excel → renvoyer le résultat → recommencer jusqu'à la réponse texte finale.
- Limite de sécurité : 15 appels d'outils au maximum par message utilisateur.
- Afficher chaque appel d'outil dans l'historique, sous forme repliable (nom de l'outil, plage, résumé).

### 3. Outils Excel à exposer au modèle

Lecture (sans confirmation) :
- `lister_feuilles()` : noms des feuilles, plage utilisée de chacune, feuille active.
- `lire_selection()` : adresse et valeurs de la sélection active.
- `lire_plage(feuille, plage)` : valeurs ET formules. Limiter à 5 000 cellules par appel ; au-delà, renvoyer une erreur qui demande une plage plus petite.
- `lire_plage_utilisee(feuille)` : idem sur la plage utilisée, avec la même limite.

Écriture (avec confirmation) :
- `ecrire_plage(feuille, plage, valeurs)` : tableau 2D. Une valeur qui commence par `=` est une formule.
- `creer_feuille(nom)`.
- `formater_plage(feuille, plage, options)` : gras, couleur de fond, format nombre (ex. `# ##0,00 €`), largeur auto des colonnes.
- `creer_tableau(feuille, plage, avec_entetes, nom)` : convertit une plage en tableau Excel.

### 4. Confirmation avant écriture (obligatoire)
- Avant chaque outil d'écriture, afficher une carte dans le panneau : action, feuille, plage, aperçu des valeurs.
- Si la plage contient déjà des données non vides, l'indiquer clairement (« écrase 12 cellules non vides »).
- Boutons « Appliquer » et « Refuser ». Un refus renvoie au modèle le résultat « refusé par l'utilisateur ».
- Option dans les réglages : « Toujours confirmer » (activée par défaut).

### 5. Prompt système
Le prompt système dit au modèle :
- qu'il travaille dans Excel sur des comptes personnels, en français ;
- de lire avant d'écrire, et de ne jamais inventer de montants ;
- de citer les cellules (ex. `Budget!C12`) quand il donne un chiffre ;
- de préférer des formules Excel à des valeurs calculées en dur, pour garder le classeur vivant ;
- d'utiliser le séparateur et le format de la langue du classeur (attention : `range.formulas` attend la syntaxe anglaise avec virgules ; utiliser `formulasLocal` seulement si besoin).

## Sécurité et confidentialité

- Clé API : saisie dans les réglages, stockée avec `OfficeRuntime.storage` (ou `localStorage` en repli). Jamais dans le code, jamais dans le dépôt Git.
- Ajouter `.env` et tout fichier de secrets au `.gitignore`.
- La clé doit venir d'un projet Google AI Studio AVEC facturation activée. Sur l'offre gratuite de l'API Gemini, Google peut utiliser les données pour améliorer ses produits, avec relecture humaine possible. C'est incompatible avec des données financières perso.
- Ne jamais envoyer au modèle plus que la plage nécessaire.
- Aucun appel réseau autre que l'API Gemini.

## Hébergement et chargement

- Développement : `npm start` (serveur HTTPS local sur `https://localhost:3000` avec certificats de dev générés par le template).
- Usage courant : build statique (`npm run build`) publié sur GitHub Pages dans un dépôt privé ou public sans secret. Mettre à jour les URL du manifeste en conséquence. Prévoir un manifeste `manifest.dev.xml` (localhost) et `manifest.prod.xml` (GitHub Pages).
- Chargement dans Excel : sideload manuel du manifeste (Accueil → Compléments → Mes compléments → Charger mon complément). Documenter la procédure pour Excel Mac, Windows et web dans le README.

## Étapes de livraison

1. Générer le projet, vérifier que le panneau vide s'ouvre dans Excel.
2. Écran Réglages et stockage de la clé.
3. Appel simple à Gemini (chat sans outils).
4. Outils de lecture + boucle agent.
5. Outils d'écriture + cartes de confirmation.
6. Prompt système, rendu Markdown, gestion des erreurs (clé invalide, quota, réseau, plage trop grande).
7. Build, manifeste prod, déploiement GitHub Pages, README.

À chaque étape : lancer `npm run lint` et `npm run build`, corriger les erreurs avant de passer à la suite.

## Critères d'acceptation

- « Résume mes dépenses du mois par catégorie » sur une feuille de transactions : le modèle lit les données, répond avec des chiffres exacts et cite les cellules.
- « Crée une feuille Synthèse avec un tableau croisé par catégorie en formules » : carte de confirmation, puis feuille créée avec des formules `SUMIFS` qui fonctionnent.
- Refuser une écriture : rien ne change dans le classeur, le modèle en tient compte.
- Clé absente ou invalide : message clair dans le panneau, sans plantage.
- Aucune clé ni donnée perso dans le dépôt Git.

## Hors périmètre

- Publication sur le Store Microsoft ou AppSource.
- Multi-utilisateur, serveur backend, authentification.
- Historique de conversation persistant entre deux ouvertures d'Excel (option future).

## Évolution possible

Garder l'appel au modèle derrière une petite interface (`LlmClient`) pour pouvoir brancher plus tard un autre fournisseur (API Claude par exemple) sans toucher à la boucle agent ni aux outils.
