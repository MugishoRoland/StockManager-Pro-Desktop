# StockManager Pro Desktop (base de données Excel)

Version pour ordinateur Windows de StockManager Pro. Mêmes fonctions que la version web 3.3 : rôles (vendeur, gestionnaire, administrateur), prix d'achat et bénéfices réservés au gestionnaire/administrateur, ventes à crédit, reçus imprimables (80 mm), échange de ventes par fichier, sauvegarde JSON. **La base de données est un fichier Excel.**

## Installer
1. Ouvrez l'onglet **Actions** du dépôt, puis le dernier « Construire le .exe Windows », et téléchargez **StockManagerPro-Setup** (ou la page **Releases** si une version est publiée).
2. Double-cliquez sur `StockManagerPro-Setup-3.3.0.exe` et suivez l'installation.
3. Au premier lancement, créez les 3 mots de passe, comme dans la version web.

## Où sont les données ?
`Documents\StockManager Pro\StockManager.xlsx` (feuilles **Produits** et **Mouvements** ; une feuille technique masquée contient les comptes). Menu **Fichier → Changer l'emplacement du fichier de données…** pour le déplacer.
- L'application enregistre automatiquement après chaque opération.
- **Fermez le fichier dans Excel avant de vendre** : tant qu'il est ouvert, l'application affiche un bandeau rouge et réessaie jusqu'à ce que vous le fermiez. Rien n'est perdu.
- Ne supprimez ni ne renommez les colonnes. Une copie automatique (`… - copie automatique.xlsx`) est faite à chaque démarrage.
- Un fichier illisible n'est jamais écrasé.
- Un seul ordinateur doit utiliser un fichier à la fois. Entre deux ordinateurs, utilisez « Envoyer mes ventes au gestionnaire ».

## Développement
```
npm install
npm test         # tests du fichier Excel et du stockage
npm start        # lancer l'application
npm run dist     # construire l'installateur (Windows)
```
