# Courrier Central

Application privée pour connecter plusieurs comptes Gmail et Hotmail/Outlook, rechercher leurs messages dans une interface unique et interroger ces comptes avec une API REST.

## Lancer en production locale

Prérequis : Node.js 22 ou plus récent, npm et OpenSSL.

Si `web/.env` n’existe pas encore, crée-le avec la commande ci-dessous. S’il existe déjà, garde-le et modifie uniquement les variables nécessaires : ne copie pas l’exemple par-dessus ta configuration actuelle.

```sh
cd web
npm install
cp .env.example .env
```

Crée trois secrets distincts avec `openssl rand -base64 32` et renseigne-les dans `.env` :

- `APP_SESSION_SECRET` : signature des sessions du tableau de bord.
- `TOKEN_ENCRYPTION_KEY` : chiffrement AES-256-GCM des jetons OAuth enregistrés.
- `MAIL_API_KEY` : secret envoyé par les clients de l’API dans l’en-tête `Authorization: Bearer …`.

Définis aussi `DASHBOARD_PASSWORD` avec un mot de passe unique d’au moins 16 caractères. Conserve `HOST=localhost` et `COOKIE_SECURE=false` pour un lancement local en HTTP. Configure Google pour Gmail et Microsoft pour Hotmail/Outlook selon les étapes ci-dessous.

```sh
npm run prod:local
```

Cette commande compile l’application puis démarre le serveur de production sur `http://localhost:3001`, sans serveur Vite. Garde le terminal ouvert pendant l’utilisation ; arrête le serveur avec `Ctrl+C`. Pour le mode développement avec rechargement à chaud, utilise `npm run dev`.

Dans **GitHub Codespaces**, le navigateur doit passer par l’URL HTTPS du port transféré, pas par `localhost`. Configure `HOST=0.0.0.0`, `COOKIE_SECURE=true` et les deux URI OAuth à partir de l’URL du port 3001 : `https://<nom-du-codespace>-3001.app.github.dev/auth/google/callback` pour Google et `https://<nom-du-codespace>-3001.app.github.dev/auth/microsoft/callback` pour Microsoft. Garde le port 3001 en visibilité **Private**. Ajoute chaque URI au fournisseur correspondant et ouvre l’application depuis l’URL transférée affichée dans l’onglet **Ports** de VS Code.

## Configurer Google OAuth et Gmail

1. Dans [Google Cloud Console](https://console.cloud.google.com/), crée un projet et active **Gmail API**.
2. Configure l’écran de consentement OAuth. Pour un projet externe encore en mode **Test**, ajoute chacune des adresses Gmail que tu veux connecter comme utilisateur test.
3. Dans **Accès aux données**, ajoute uniquement le scope `https://www.googleapis.com/auth/gmail.readonly`. L’application peut ainsi rechercher et lire les messages, mais pas les envoyer, modifier ou supprimer.
4. Crée un identifiant client OAuth de type **Application Web**. Ajoute l’URI de redirection exacte `http://localhost:3001/auth/google/callback` dans les URI de redirection autorisés.
5. Copie l’identifiant et le secret du client dans `GOOGLE_CLIENT_ID` et `GOOGLE_CLIENT_SECRET` de `.env`. Garde `GOOGLE_REDIRECT_URI=http://localhost:3001/auth/google/callback` pour le développement local.
6. Redémarre l’application, ouvre **Comptes mail** et ajoute les comptes un par un. Pour chaque compte, sélectionne l’adresse Google correspondante et accepte l’accès en lecture seule.

**À savoir pour le mode Test :** les jetons de renouvellement OAuth des applications externes en test expirent généralement après 7 jours pour les scopes Gmail. Il faudra reconnecter les comptes. Avant une utilisation cloud durable ou un partage avec d’autres personnes, vérifie les exigences de vérification OAuth de Google : `gmail.readonly` est un scope restreint et l’accès aux données depuis un serveur peut demander une vérification de l’application et une évaluation de sécurité. Consulte la [documentation Google sur la vérification des scopes restreints](https://developers.google.com/identity/protocols/oauth2/production-readiness/restricted-scope-verification).

## Configurer IMAP OAuth pour Hotmail/Outlook

1. Dans le [portail Microsoft Entra](https://entra.microsoft.com/), ouvre **App registrations / Inscriptions d’applications** et crée une inscription.
2. Pour **Supported account types / Types de comptes pris en charge**, choisis **Personal Microsoft accounts only / Comptes Microsoft personnels uniquement** pour les adresses Hotmail, Outlook.com et Live.
3. Dans **Authentication / Authentification**, ajoute une plateforme **Web** avec l’URI de redirection correspondant à ton environnement : `http://localhost:3001/auth/microsoft/callback` en local simple, ou `https://<nom-du-codespace>-3001.app.github.dev/auth/microsoft/callback` dans Codespaces. L’URI doit correspondre exactement à `MICROSOFT_REDIRECT_URI`.
4. Dans **API permissions / Autorisations API**, ajoute l’autorisation **déléguée** `IMAP.AccessAsUser.All` sous **Office 365 Exchange Online**. Ne choisis pas une autorisation d’application. Cette permission permet de lire, créer, modifier et supprimer des messages via IMAP au nom de l’utilisateur (mais pas d’en envoyer). Le flux OAuth demande aussi `offline_access` pour renouveler la connexion.
5. Dans **Certificates & secrets / Certificats et secrets**, crée un secret client et copie sa **valeur** immédiatement. Dans `.env`, renseigne `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET` et `MICROSOFT_REDIRECT_URI`. Ne partage pas le secret et ne le colle pas dans le dépôt.
6. Dans Outlook.com, vérifie que l’accès IMAP est activé dans **Paramètres → Courrier → Transfert et IMAP** si cette option est proposée.
7. Redémarre `npm run prod:local`, ouvre **Comptes de messagerie**, saisis ton adresse Hotmail/Outlook puis clique **Connecter**. Dans la page Microsoft, connecte-toi à cette même adresse et accepte l’autorisation IMAP.

Outlook.com exige OAuth 2.0 pour IMAP : le mot de passe seul ou l’authentification Basic ne fonctionne pas. L’application se connecte au serveur `outlook.office365.com` sur le port `993` avec TLS et XOAUTH2. Son code recherche et lit les en-têtes; il n’utilise pas les fonctions IMAP d’écriture, de suppression ou d’envoi. Cependant, le jeton OAuth autorise techniquement ces opérations : protège le serveur et ses secrets. La recherche unifiée envoie les mots-clés aux deux fournisseurs; les opérateurs Gmail ne sont pas tous pris en charge par Outlook. L’aperçu (`snippet`) est vide pour Outlook.

## API REST

L’API est disponible à `GET /api/v1/messages`. La recherche utilise les mots-clés du fournisseur; les opérateurs Gmail ne s’appliquent pas tous à Outlook :

```sh
curl \
  -H "Authorization: Bearer $MAIL_API_KEY" \
  --get "https://votre-domaine/api/v1/messages" \
  --data-urlencode "q=facture" \
  --data-urlencode "maxResults=10"
```

Paramètres facultatifs :

- `q` : mots-clés ou expression de recherche (512 caractères maximum). Sans requête, la recherche porte sur les 30 derniers jours. Les opérateurs avancés disponibles varient selon le fournisseur.
- `account` : adresse d’un compte connecté pour limiter la recherche à cette boîte.
- `provider` : `google` ou `microsoft`, facultatif pour limiter le fournisseur interrogé.
- `maxResults` : nombre de messages par compte, de 1 à 20 (10 par défaut).

La réponse contient les en-têtes, le compte correspondant et les éventuelles erreurs par compte. Le corps complet des messages n’est pas renvoyé. Ne place jamais `MAIL_API_KEY` dans du code navigateur ou un dépôt ; transmets-la aux intégrations via leur gestionnaire de secrets.

## Déploiement cloud

Pour l’hébergement cloud plus tard : utilise un service Node.js avec HTTPS et un volume persistant pour `DATABASE_PATH` (par défaut `./data/courrier-central.sqlite`). Configure les secrets dans l’hébergeur, utilise `HOST=0.0.0.0` et `COOKIE_SECURE=true`, puis adapte les URI `GOOGLE_REDIRECT_URI` et `MICROSOFT_REDIRECT_URI` à l’URL HTTPS publique et reporte-les dans les clients OAuth correspondants. Exécute une seule instance ; ne déploie pas cette version sur un hébergement statique ou sans stockage persistant.

Commandes de production :

```sh
npm run build
npm start
```

Conserve `TOKEN_ENCRYPTION_KEY` en lieu sûr et sauvegarde-la séparément de la base. Si elle est perdue, les jetons enregistrés ne pourront plus être déchiffrés et les comptes devront être reconnectés. Pour révoquer l’accès, déconnecte le compte dans le site et, au besoin, retire l’accès de l’application dans les paramètres de sécurité Google ou Microsoft du compte.

## Vérifications

```sh
npm test
npm run lint
npm run build
```
