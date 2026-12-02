# MANZILKOM IMMOBILIER — site piloté par Excel

Site bilingue français / arabe pour GitHub Pages. Aucun outil à installer, aucun code à écrire.

## Contenu du dossier
- `index.html`, `style.css`, `script.js` : le site (ne pas modifier)
- `biens.xlsx` : **votre catalogue** (onglet « Biens » + onglet « Mode d'emploi »)
- `photos/` : un dossier par bien, nommé comme sa référence (`photos/MZ001/1.jpg`, `2.jpg`…)
- `assets/` : logo Manzilkom

## Mettre en ligne (première fois)
1. Décompressez le ZIP sur votre ordinateur.
2. Sur github.com, ouvrez votre dépôt (ou créez-en un nouveau) puis **Add file → Upload files**.
3. Glissez **le contenu** du dossier (pas le ZIP) : `index.html`, `style.css`, `script.js`, `biens.xlsx`, les dossiers `assets` et `photos`. Cliquez **Commit changes**.
4. **Settings → Pages → Deploy from a branch → main → / (root) → Save**.
5. Attendez 1 à 2 minutes, ouvrez l'adresse du site, actualisez avec Ctrl + F5.

## Ajouter ou modifier un bien
1. Ouvrez `biens.xlsx`, ajoutez une ligne (ou modifiez-en une). Suivez l'onglet « Mode d'emploi ».
2. Préparez les photos : dossier `photos/<Ref>/` avec `1.jpg`, `2.jpg`, `3.jpg`… (la 1 est la photo principale).
3. Sur GitHub : **Add file → Upload files**, glissez `biens.xlsx` (même nom : il remplace l'ancien) et le dossier `photos`. **Commit changes**.
4. Attendez 1 à 2 minutes et actualisez le site.

Un bien vendu ou loué : changez simplement la colonne `Statut`.

## Important
- Les 6 biens et leurs photos sont des **exemples** : supprimez les lignes d'exemple et les dossiers `photos/MZ001` à `MZ006` quand vous ajoutez vos vrais biens.
- Le site doit être ouvert depuis son adresse GitHub Pages. Ouvrir `index.html` directement depuis l'ordinateur n'affiche pas les biens (limite des navigateurs).
- Demandes d'infos et de visites : elles ouvrent WhatsApp (06 78 52 51 53) avec un message prérempli (bien, prix, lien, nom, date de visite). Aucune donnée n'est enregistrée sur le site.
- Pour changer le numéro WhatsApp : remplacez `212678525153` dans `index.html` et `script.js`.
- L'arabe : à faire relire par un arabophone avant diffusion.
