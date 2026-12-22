# Gestion des dépenses familiales

Application web Node.js pour gérer les dépenses quotidiennes, le compte boutique, les bilans mensuels et les exports Excel annuels.

## Pré-requis

- Node.js 18+
- npm
- PostgreSQL 14+

## Installation

```bash
npm install
cp .env.example .env
npm run create-admin
npm start
```

Le site est ensuite disponible sur http://localhost:3000.
Avant `npm run create-admin`, renseignez `ADMIN_EMAIL` et un mot de passe de 8
à 128 caractères dans `.env`. Le compte administrateur doit être créé avant la
première connexion.

Sur Render sans Shell ni commande de pré-déploiement payante, définissez
temporairement `ADMIN_EMAIL` et `ADMIN_PASSWORD` dans les variables du service,
puis utilisez comme **Start Command** `npm run bootstrap-admin && npm start`.
Au premier démarrage, le script crée un compte uniquement si la table des
utilisateurs est vide ; les démarrages suivants ne modifient jamais un compte
existant. Après confirmation dans les logs, retirez les deux variables
`ADMIN_EMAIL` et `ADMIN_PASSWORD` ; la commande de démarrage peut rester en place.

La connexion utilise `DATABASE_URL` ou les variables `PGHOST`, `PGPORT`,
`PGDATABASE`, `PGUSER` et `PGPASSWORD`. Pour un serveur local avec
authentification par socket, `PGHOST=/var/run/postgresql` et un rôle PostgreSQL
correspondant à l’utilisateur du système suffisent.

## Gestionnaire de base de données de secours

Le compte distinct de gestionnaire est authentifié sans consulter PostgreSQL et
n’est jamais créé dans la base. Utilisez le formulaire unique `/login` avec
`DB_MANAGER_USERNAME` et le mot de passe correspondant. Si PostgreSQL est
disponible, il ouvre la même interface et les mêmes droits que le compte
administrateur existant. Si la base est indisponible, il reste possible
d’accéder à la page Sauvegardes pour restaurer une copie locale ou Cloudflare R2.
Le compte gestionnaire reste configuré hors base de données.

Configurez `DB_MANAGER_USERNAME` et `DB_MANAGER_PASSWORD_HASH` dans `.env`.
Pour générer le hash scrypt du mot de passe sans l’afficher pendant la saisie :

```bash
npm run hash-db-manager-password
```

Copiez le hash affiché dans `DB_MANAGER_PASSWORD_HASH` et choisissez un
identifiant dans `DB_MANAGER_USERNAME`. Le générateur exige un mot de passe
d’au moins 8 caractères. Gardez `.env` confidentiel et hors du
contrôle de version. Pour renouveler le secret, générez un nouveau hash,
remplacez sa valeur dans `.env` puis redémarrez l’application ; les sessions
de secours existantes seront invalidées. Si l’une des variables est absente ou
invalide, la connexion de secours est refusée avec un message explicite.

## Fonctionnalités

- Dashboard avec synthèse mensuelle
- Gestion des dépenses ordinaires
- Gestion des logements, locataires, loyers et paiements partiels
- Suivi des recettes, de l’épargne et des soldes mensuels
- Gestion autonome du compte boutique
- Catégories personnalisables
- Bilans mensuels
- Export Excel annuel
- Sauvegardes PostgreSQL locales au format custom (`pg_dump`)
- Import initial de fichiers Excel avec prévisualisation
- Détection de doublons potentiels dans les anciens imports
- Sauvegarde optionnelle vers Cloudflare R2
- Restauration de sauvegardes locales depuis l’interface
- Consultation et restauration des sauvegardes R2 depuis l’interface

## Sauvegarde

La base PostgreSQL est sauvegardée dans `data/backups/` via la route `/backup`.
Les sauvegardes sont vérifiées avec `pg_restore --list` avant d’être proposées.
Si `R2_BUCKET`, `R2_ACCOUNT_ID`, `R2_ACCESS_KEY_ID` et `R2_SECRET_ACCESS_KEY`
sont configurées dans `.env`, les copies sont également envoyées vers
Cloudflare R2 et apparaissent dans la section distante de la page Sauvegardes.
Sans ces quatre variables, seules les copies locales sont affichées.

### Sauvegardes automatiques et alerte d’expiration Render

Le serveur lance le planificateur au démarrage puis toutes les 24 heures. Il
crée une sauvegarde vérifiée et l’envoie vers Cloudflare R2 du jour J+1 au J+30
après la création de la base. Les alertes sont envoyées à
`aminatat1443@gmail.com` à J+28, J+29 et J+30 via l’API transactionnelle Brevo.
La date communiquée pour cette base est le 17 décembre 2026 : configurez
`DATABASE_CREATED_AT=2026-12-17` dans les variables du service Render.

Configurez aussi dans Render :

- `BREVO_API_KEY` et `BREVO_FROM_EMAIL` : clé API Brevo et expéditeur vérifié
  dans Brevo. `BREVO_FROM_NAME` est facultative.
- Les quatre variables Cloudflare R2 décrites ci-dessus. Elles sont
  nécessaires pour conserver les sauvegardes hors du disque temporaire Render.

Le planificateur est entièrement dans le code de l’application et ne requiert
ni GitHub Actions ni tâche Cron Render. Il ne peut toutefois s’exécuter que
pendant que le processus Render tourne ; si Render suspend le service, le
planificateur reprend au prochain démarrage et crée alors la sauvegarde du jour.

## Migration initiale depuis SQLite

Après avoir configuré et créé la base PostgreSQL cible, sauvegardez le fichier
SQLite existant puis lancez une seule fois :

```bash
npm run migrate:sqlite
```

Le script conserve les identifiants, importe toutes les tables métier et vérifie
les nombres de lignes ainsi que les totaux des dépenses et des marchandises.
Le fichier SQLite n’est pas supprimé.

## Structure

- `src/db.js` : connexion PostgreSQL et schéma initial
- `src/migrate-sqlite-to-postgres.js` : transfert ponctuel depuis SQLite
- `src/app.js` : routes Express et logique métier
- `views/` : templates EJS
- `public/` : feuilles de style
- `data/` : fichiers d’import et sauvegardes PostgreSQL
# app-depenses
