# Zendesk Outlook Add-in

Un add-in Outlook qui permet aux agents Zendesk de voir leurs tickets ouverts directement dans Outlook et de détecter si l'expéditeur d'un email a des tickets en cours.

## 🎯 Fonctionnalités

### ✅ Liste de tickets (Todo)
- Affiche tous vos tickets Zendesk non fermés (nouveau, ouvert, en attente)
- Filtrage par statut et priorité
- Vue en temps réel avec actualisation
- Clic sur un ticket pour l'ouvrir dans Zendesk

### 👤 Détection de tickets par expéditeur
- Lors de la lecture d'un email, l'add-in vérifie automatiquement si l'expéditeur a des tickets ouverts
- Badge visuel indiquant le nombre de tickets
- Accès rapide aux tickets de l'expéditeur

### 🎨 Interface intuitive
- Design moderne et responsive
- Codes couleur par priorité (urgent, haute, normale, basse)
- Indicateurs de statut clairs

## 📋 Prérequis

- **Outlook** (Desktop, Web ou Mac)
- **Compte Zendesk** avec accès agent
- **API Token Zendesk** ([Comment obtenir un token](https://support.zendesk.com/hc/fr/articles/226022787))

## 🚀 Installation

### 1. Cloner le projet

```bash
git clone <votre-repo>
cd zendesk-outlook
```

### 2. Installer les dépendances

```bash
npm install
```

### 3. Générer les certificats SSL (pour développement local)

```bash
npx office-addin-dev-certs install
```

### 4. Créer un serveur local

Pour tester l'add-in en développement, vous devez servir les fichiers via HTTPS. Vous pouvez utiliser:

**Option A: Serveur simple avec http-server**
```bash
npm install -g http-server
http-server -p 3000 -S -C ~/.office-addin-dev-certs/localhost.crt -K ~/.office-addin-dev-certs/localhost.key
```

**Option B: Live Server (VS Code)**
- Installer l'extension "Live Server"
- Configurer pour utiliser le port 3000
- Lancer le serveur

### 5. Charger l'add-in dans Outlook

#### Outlook Desktop (Windows/Mac)
1. Ouvrir Outlook
2. Aller dans **Fichier > Obtenir des compléments**
3. Sélectionner **Mes compléments** > **Compléments personnalisés**
4. Cliquer sur **Ajouter un complément personnalisé > Ajouter à partir d'un fichier**
5. Sélectionner le fichier `manifest.xml`

#### Outlook Web
1. Aller sur [outlook.office.com](https://outlook.office.com)
2. Cliquer sur ⚙️ (Paramètres) > **Afficher tous les paramètres Outlook**
3. Aller dans **Général > Gérer les compléments**
4. Cliquer sur **+ Ajouter un complément personnalisé**
5. Sélectionner **Ajouter à partir d'un fichier** et choisir `manifest.xml`

## ⚙️ Configuration

### Obtenir votre API Token Zendesk

1. Connectez-vous à votre compte Zendesk
2. Allez dans **Admin (⚙️) > Canaux > API**
3. Dans la section **Token Access**, activez l'accès par token
4. Cliquez sur **Ajouter un token API**
5. Donnez un nom au token et copiez-le (vous ne pourrez le voir qu'une fois!)

### Configurer l'add-in

1. Ouvrez un email dans Outlook
2. Cliquez sur le bouton **Mes Tickets** dans le ruban
3. Cliquez sur **⚙️ Configuration**
4. Remplissez les champs:
   - **Sous-domaine Zendesk**: Le nom de votre instance (ex: "votre-entreprise" pour votre-entreprise.zendesk.com)
   - **Email**: Votre adresse email Zendesk (ex: agent@example.com)
   - **API Token**: Le token que vous avez généré
5. Cliquez sur **Enregistrer**

## 📖 Utilisation

### Voir vos tickets
1. Ouvrez n'importe quel email dans Outlook
2. Cliquez sur **Mes Tickets** dans le ruban
3. Vos tickets non fermés s'affichent automatiquement
4. Utilisez les filtres pour trier par statut ou priorité
5. Cliquez sur un ticket pour l'ouvrir dans Zendesk

### Vérifier les tickets d'un expéditeur
1. Ouvrez un email
2. Le panneau affiche automatiquement si l'expéditeur a des tickets ouverts
3. Un badge indique le nombre de tickets
4. Cliquez sur le badge pour voir les détails

### Actualiser les données
- Cliquez sur le bouton 🔄 pour actualiser manuellement

## 🏗️ Structure du projet

```
zendesk-outlook/
├── manifest.xml              # Configuration de l'add-in Office
├── package.json              # Dépendances npm
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html    # Interface utilisateur principale
│   │   ├── taskpane.css     # Styles
│   │   ├── taskpane.js      # Logique UI
│   │   └── zendesk-api.js   # Intégration API Zendesk
│   └── commands/
│       └── commands.html     # Commandes Office
└── assets/
    └── (icônes à ajouter)
```

## 🔧 Développement

### Lancer en mode développement

```bash
npm start
```

### Valider le manifest

```bash
npm run validate
```

### Déboguer

- **Outlook Desktop**: Utilisez F12 pour ouvrir les DevTools
- **Outlook Web**: Ouvrez les DevTools du navigateur (F12)

## 🛡️ Sécurité

- Les identifiants Zendesk sont stockés de manière sécurisée via `Office.context.roamingSettings`
- Les tokens ne sont jamais exposés dans les logs
- Utilisez HTTPS en production
- **Important**: Ne committez jamais vos tokens dans Git

## 📝 API Zendesk utilisée

L'add-in utilise les endpoints suivants:
- `GET /api/v2/users/me.json` - Informations de l'agent connecté
- `GET /api/v2/search.json` - Recherche de tickets
- `GET /api/v2/tickets/{id}.json` - Détails d'un ticket
- `GET /api/v2/users/{id}.json` - Informations d'un utilisateur

## 🐛 Dépannage

### L'add-in ne s'affiche pas
- Vérifiez que le serveur local tourne sur le port 3000
- Vérifiez que le certificat SSL est installé
- Redémarrez Outlook

### Erreur de connexion Zendesk
- Vérifiez vos identifiants (sous-domaine, email, token)
- Assurez-vous que l'API est activée dans votre compte Zendesk
- Vérifiez que votre token n'a pas expiré

### Les tickets ne s'affichent pas
- Vérifiez que vous avez des tickets assignés
- Regardez la console pour les erreurs (F12)
- Essayez de cliquer sur 🔄 pour actualiser

## 🚀 Déploiement en production

Pour déployer en production:
1. Hébergez les fichiers sur un serveur HTTPS (Azure, AWS, etc.)
2. Mettez à jour les URLs dans `manifest.xml`
3. Distribuez le manifest via le Microsoft 365 Admin Center

## 📄 Licence

MIT

## 🤝 Contribution

Les contributions sont les bienvenues! N'hésitez pas à ouvrir une issue ou une PR.

## ✨ Fonctionnalités futures possibles

- [ ] Notifications push pour nouveaux tickets
- [ ] Répondre aux tickets depuis Outlook
- [ ] Créer un ticket depuis un email
- [ ] Statistiques de tickets
- [ ] Support multi-langues
- [ ] Mode sombre
- [ ] Synchronisation bidirectionnelle email ↔ ticket

---

Développé avec ❤️ pour les agents Zendesk
