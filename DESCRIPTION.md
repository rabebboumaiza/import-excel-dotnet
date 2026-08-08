# Description complète du plugin : Outil d'import Excel

## Vue d'ensemble
Plugin d'import Excel pour AtooERP (Windows Forms, C#). Importe des données Excel dans MySQL en utilisant des modèles XML qui définissent la structure, les règles de validation et les opérations SQL.

## Architecture
- **Framework** : .NET Framework 4.7.2
- **Interface** : DevExpress v22.2
- **Base de données** : MySQL (MySql.Data 8.0.33)
- **Excel** : EPPlus 8.2.1
- **Configuration** : JSON (config.json)

## Composants principaux

### 1. Form1 - Sélection du modèle XML
**Objectif** : Sélectionner et valider les fichiers de modèle XML.

**Fonctionnalités** :
- Parcourir un dossier contenant des fichiers XML
- Grille listant tous les fichiers XML du dossier sélectionné
- Sélection visuelle : ligne sélectionnée surlignée en jaune
- Validation XML :
  - Structure XML valide
  - Élément racine doit être `<modele>`
  - Doit contenir `<colonnes>` avec au moins une `<colonne>`
  - Chaque colonne doit avoir : `nom`, `type`, `nullable`
- Chargement automatique des fichiers XML depuis un dossier par défaut au démarrage
- Double-clic ou bouton pour sélectionner un fichier XML et passer à Form2

**Méthodes clés** :
- `LoadXmlFilesSilent()` - Charge automatiquement les fichiers XML sans messages
- `ValidateXmlFile()` - Valide la structure XML
- `ValidateXmlStructure()` - Valide le schéma XML

### 2. Form2 - Import Excel et traitement des données
**Objectif** : Importer des fichiers Excel, valider les données et les enregistrer en base de données.

**Workflow principal** :
1. Upload du fichier Excel
2. Valider les contraintes
3. Vérification (script SQL optionnel)
4. Exécuter (insérer/mettre à jour les données)
5. Enregistrer (persister en base de données)

**Fonctionnalités** :

#### a) Upload Excel (`uploadButton_Click`) :
- Ouvre un dialogue pour sélectionner un fichier Excel (.xlsx, .xls)
- Lit le fichier Excel en utilisant EPPlus
- Mappe les colonnes Excel aux colonnes définies dans le XML
- Affiche les données dans une grille DevExpress éditable
- Affiche le contenu XML dans une zone de texte (masquée par défaut)

#### b) Validation des données (`validerContraintesButton_Click`) :
- Valide toutes les cellules selon les contraintes XML :
  - Vérification de type (string, number, date, bool, double, decimal)
  - Nullable/not null
  - MaxLength pour les chaînes
  - Validation de format (dates, nombres)
- Validation en temps réel lors de l'édition d'une cellule
- Cellules invalides surlignées en rouge
- Popup d'erreurs avec détails

#### c) Vérification (`verifButton_Click`) :
- Extrait le script SQL depuis `<scriptaverifier>` dans le XML
- Exécute le script sur la base de données MySQL
- Vérifie la connexion avant l'exécution
- Affiche le résultat de la vérification

#### d) Exécution (`executerButton_Click`) :
- Extrait le script SQL depuis `<scriptaexecuter>` dans le XML
- Exécute le script (généralement INSERT/UPDATE)
- Valide les données avant l'exécution
- Affiche les messages de succès/échec

#### e) Enregistrement (`enregistrerButton_Click`) :
- Enregistre les données validées dans la base de données MySQL
- Utilise les paramètres de connexion depuis config.json
- Crée/met à jour les tables selon la structure XML

#### f) Grille de données :
- Grille éditable avec DevExpress GridControl
- Validation en temps réel lors des modifications de cellules
- Codage couleur : cellules invalides en rouge
- Ajustement automatique des colonnes et défilement horizontal
- Surlignage des lignes pour améliorer la lisibilité

### 3. XmlDataManager - Gestion des données partagées
**Objectif** : Gère le partage des données XML entre Form1 et Form2.

**Fonctionnalités** :
- Classe statique pour le partage du contenu XML
- Suit le chemin du fichier XML et la date de dernière modification
- Recharge automatiquement si le fichier XML est modifié
- Fournit la propriété `HasXmlData` pour vérifier si un XML est chargé

## Structure du modèle XML

Le plugin attend des fichiers XML avec cette structure :

```xml
<?xml version="1.0" encoding="UTF-8"?>
<modele>
  <line>2</line>  <!-- Ligne Excel à partir de laquelle commencer la lecture -->
  <colonnes>
    <colonne nom="nom_colonne" type="string|number|date|bool|double|decimal" 
             nullable="not null|null" maxlength="50"/>
  </colonnes>
  <scriptaverifier>
    <!-- Script SQL optionnel pour la vérification -->
    SELECT COUNT(*) FROM table WHERE condition;
  </scriptaverifier>
  <scriptaexecuter>
    <!-- Script SQL à exécuter (INSERT/UPDATE) -->
    INSERT INTO table VALUES (...);
  </scriptaexecuter>
</modele>
```

**Types de colonnes supportés** :
- `string` - Données texte
- `number` - Valeurs entières
- `date` - Valeurs de date
- `bool` - Booléen (true/false)
- `double` - Nombres à virgule flottante
- `decimal` - Nombres décimaux

## Configuration

Le plugin utilise `config.json` pour les paramètres de base de données :

```json
{
  "databaseName": "test_excel",
  "serverName": "localhost"
}
```

**Connexion à la base de données** :
- Serveur : Depuis config.json (par défaut : localhost)
- Utilisateur : root
- Mot de passe : 1261986 (codé en dur)
- Base de données : Depuis config.json

## Fonctionnalités principales

1. **Workflow en deux formulaires** :
   - Form1 : Sélection du modèle XML
   - Form2 : Import Excel et traitement

2. **Configuration pilotée par XML** :
   - Définitions de colonnes
   - Règles de validation
   - Scripts SQL pour vérification et exécution

3. **Validation des données** :
   - Vérification de type
   - Contraintes nullable
   - MaxLength pour les chaînes
   - Retour de validation en temps réel

4. **Intégration base de données** :
   - Gestion de la connexion MySQL
   - Exécution de scripts SQL
   - Persistance des données

5. **Expérience utilisateur** :
   - Retour visuel (codage couleur)
   - Messages d'erreur détaillés
   - Indicateurs de chargement pendant le traitement
   - Popups défilables pour le contenu long

6. **Gestion des erreurs** :
   - Messages de validation complets
   - Gestion des erreurs de connexion à la base de données
   - Gestion des erreurs d'opérations sur fichiers

## Détails techniques

- Utilise la réflexion pour accéder dynamiquement aux propriétés des lignes
- Délais basés sur Timer pour la synchronisation de l'interface utilisateur
- Gestion de fichiers temporaires pour le traitement XML
- DevExpress GridControl pour l'affichage et l'édition des données
- EPPlus pour la lecture des fichiers Excel
- MySql.Data pour les opérations sur la base de données

## Résumé du workflow

1. L'utilisateur sélectionne un modèle XML dans Form1
2. Le XML est validé et stocké dans XmlDataManager
3. Form2 s'ouvre automatiquement
4. L'utilisateur télécharge un fichier Excel
5. Les données sont chargées et affichées dans la grille
6. L'utilisateur peut éditer les données directement dans la grille
7. La validation vérifie toutes les contraintes
8. La vérification exécute un script SQL optionnel
9. L'exécution exécute le script SQL pour sauvegarder les données
10. L'enregistrement persiste les données dans la base de données MySQL

## Conclusion

Ce plugin offre un moyen structuré d'importer des données Excel dans une base de données MySQL avec validation, vérification et exécution, le tout configuré via des modèles XML.

