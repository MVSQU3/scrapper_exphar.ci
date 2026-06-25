# Scraper Exphar CI → Google Sheets

Scrape l'annuaire des pharmaciens d'Exphar CI et envoie les données dans un Google Sheet.

## Setup rapide

### 1. Installer les dépendances

```bash
cd scraper-exphar
npm init -y
npm install puppeteer googleapis
```

### 2. Créer un compte de service Google

1. Va sur [Google Cloud Console](https://console.cloud.google.com/)
2. Crée un projet (ou utilise un existant)
3. Active l'**API Google Sheets** : APIs & Services → Bibliothèque → cherche "Google Sheets API" → Activer
4. Crée un compte de service : APIs & Services → Identifiants → Créer des identifiants → Compte de service
5. Télécharge la clé JSON → renomme-la `credentials.json` et place-la dans ce dossier
6. **Important** : copie l'email du compte de service (ex: `mon-scraper@mon-projet.iam.gserviceaccount.com`)

### 3. Préparer le Google Sheet

1. Crée un Google Sheet
2. Renomme la première feuille en `Pharmacies`
3. Partage le Sheet avec l'email du compte de service (en **Éditeur**)
4. Copie l'ID du Sheet depuis l'URL : `https://docs.google.com/spreadsheets/d/**CECI_EST_L_ID**/edit`

### 4. Configurer et lancer

```bash
# Option A : variables d'environnement
SPREADSHEET_ID="ton_id_ici" node scrape-exphar.js

# Option B : modifier directement dans le fichier
# Ouvre scrape-exphar.js et remplace METTRE_TON_SPREADSHEET_ID_ICI
node scrape-exphar.js
```

## Résultat

Le script va :
- Scraper toutes les pages du tableau DataTables
- Dédupliquer les entrées
- Sauvegarder un CSV local (`pharmacies-exphar.csv`)
- Écrire les données dans le Google Sheet avec en-têtes en gras

Colonnes : **Nom**, **Établissement**, **Localisation**, **Ville**, **Pays**, **Téléphone/Email**
