# Courriers du Pôle Arbitrage 24

Tableau de bord des dossiers (GitHub Pages) → script Google Apps Script (boîte Gmail du pôle). Parcours d’un dossier : 1. mail d’information à l’arbitre (à copier, 4 jours pour répondre) → 2. vote WhatsApp → 3. rédaction du courrier, envoyé en PDF au bureau pour validation → 4. envoi à la secrétaire du District pour l’arbitre et son club.

```
docs/index.html        front (formulaire, relecture, aperçu)
apps-script/Code.gs    backend (PDF, envoi, numérotation, journal)
```

## 0. Créer le dépôt GitHub
1. github.com → New repository (nom au choix, par exemple `courriers-pa24`). Choisir **Public** : GitHub Pages ne marche pas sur un dépôt privé avec un compte gratuit. Le dépôt ne contient aucun secret (le code d’accès, le jeton Notion et les adresses restent dans Google et Firebase).
2. Add file → Upload files, puis déposer le **contenu** du dossier `pa24` (dossiers `docs` et `apps-script`, et ce `README.md`), de façon que `docs/` soit à la racine du dépôt. Commit.

## 1. Préparer Google (compte Gmail du pôle)
1. **Modèle** : importer la trame Word dans le Drive, l’ouvrir en Google Doc, puis y placer ces marqueurs, chacun seul dans son paragraphe ou à sa place : `{{DATE}}`, `{{DEST}}`, `{{REFS}}`, `{{CORPS}}` (le courrier entier, de « Monsieur, » à la salutation finale), `{{SIGN1}}`, `{{SIGN2}}`. L’en-tête, le logo et le pied de page restent ceux de la trame.
2. **Dossier Drive** pour les PDF archivés.
3. **Google Sheet** vide (les onglets `Dossiers` et `Journal` se créent tout seuls).
4. Noter l’ID de chacun (la partie longue de l’URL).

## 2. Déployer le script
1. script.google.com → Nouveau projet, coller `Code.gs`. Paramètres du projet → cocher « Afficher le fichier manifeste appsscript.json » et y coller le contenu de `apps-script/appsscript.json`. Renseigner `CFG` (code d’accès, 3 ID, adresse du bureau, adresse de la secrétaire).
2. Exécuter la fonction `autoriser` une fois et accepter les autorisations.
3. Déployer → Application Web → Exécuter en tant que : **moi** → Accès : **tout le monde**. Copier l’URL `…/exec`.

## 3. Publier le front
1. Dans `docs/index.html`, remplacer `COLLER_ICI_URL_DU_SCRIPT` par l’URL `…/exec`.
2. Dans le dépôt : Settings → Pages → Source : branche `main`, dossier `/docs`.
3. Ouvrir l’adresse Pages, saisir le code d’accès une fois (il est mémorisé sur l’appareil).

## Notes
- La numérotation `PA24-2025/2026-NN` suit le nombre de lignes du Sheet. Pour la saison suivante, changer `SAISON` et vider le Sheet.
- Après toute modification de `Code.gs`, redéployer (Gérer les déploiements → nouvelle version).
- Quota Gmail : environ 100 envois par jour.

## 4. Réglages dans Firestore (membres du bureau, secrétaire, mode d’envoi)
1. Console Firebase : créer un projet, activer **Firestore** (règles : `allow read, write: if false;` — seul le script y accède).
2. Apps Script → Paramètres du projet → **Projet Google Cloud** → changer de projet → coller le *numéro* du projet Firebase. Activer l’API Cloud Firestore sur ce projet.
3. Renseigner `FIREBASE_PROJECT` dans `CFG`, relancer `autoriser`, redéployer (Gérer les déploiements → modifier → nouvelle version).
4. Dans l’appli, bouton ⚙ : ajouter les membres du bureau, l’adresse de la secrétaire, choisir « Brouillon Gmail » ou « Envoi direct ». Tant que Firestore n’est pas configuré, les adresses de `CFG` servent de valeurs par défaut.

Les brouillons se créent dans la boîte Gmail du pôle (celle du script) : Ben s’y connecte, ouvre le brouillon (lien dans l’appli) et clique sur Envoyer.

## 5. Base Notion des arbitres
1. notion.so/profile/integrations → créer une intégration interne, copier le jeton.
2. Sur la base des arbitres : menu ⋯ → Connexions → ajouter l’intégration.
3. Apps Script → Paramètres du projet → Propriétés du script → `NOTION_TOKEN` = le jeton. Renseigner `NOTION_DB` (ID de la base) dans `CFG`.
4. Dans le formulaire d’un dossier, « Chercher dans la base des arbitres » préremplit nom, e-mail, club, civilité et fonction. Si un champ reste vide, adapter les noms de colonnes dans `NOTION_MAP`.
