# Comparateur CA N / N-1

Petit outil statique prêt à mettre sur GitHub pour analyser des exports Excel de CA par famille.

## Ce que fait l'outil

- charge un ou plusieurs fichiers Excel (`.xlsx` / `.xls`)
- détecte automatiquement les blocs magasins dans le fichier
- gère les fichiers contenant plusieurs magasins dans une seule feuille
- permet de sélectionner les magasins voulus
- permet de sélectionner précisément les mois voulus
- calcule automatiquement :
  - CA N
  - CA N-1
  - écart
  - évolution %
- affiche le détail :
  - global
  - par magasin
  - par mois
  - par famille
- exporte les tableaux en CSV

## Déploiement simple

### Option 1 — GitHub Pages

1. crée un dépôt GitHub
2. envoie tous les fichiers de ce dossier dans le dépôt
3. active GitHub Pages sur la branche principale
4. ouvre le site généré

### Option 2 — Hostinger / hébergement statique

Envoie simplement les fichiers à la racine de ton hébergement.
Aucune base de données ni backend n'est nécessaire.

## Structure

- `index.html`
- `styles.css`
- `app.js`
- `demo/` (facultatif)

## Important

- l'outil additionne les magasins portant le même nom si tu charges plusieurs sources contenant ce même magasin
- si un magasin est détecté plusieurs fois, un message d'alerte s'affiche
- évite donc de charger deux fois le même export si tu ne veux pas doubler les montants

## Format attendu

L'outil a été conçu pour des fichiers du type :

- ligne 3 : nom du magasin + en-têtes des mois
- ligne 4 : colonnes `CA` / `CA (N-1)`
- colonne A : famille
- colonne B : sous-famille

Il sait gérer :

- un fichier avec 1 magasin
- un fichier avec plusieurs magasins dans la même feuille

## Démo locale

Tu peux ouvrir `index.html` directement dans ton navigateur.

Si tu veux utiliser le bouton **Charger les fichiers de démo**, place les fichiers Excel dans un dossier `demo/` avec ces noms :

- `CHOLET_CA_FAMILLE_mars_2026.xlsx`
- `BRETAGNE_CA_FAMILLE_mars_2026.xlsx`
