# Plugin d'import Excel pour ERP - Description CV

## Contexte du projet

Développement d'un plugin d'import de données Excel vers MySQL pour le système ERP AtooERP, permettant l'importation automatisée et validée de données via des modèles XML configurables.

## Technologies utilisées

- **Langage** : C# (.NET Framework 4.7.2)
- **Interface** : Windows Forms avec DevExpress v22.2
- **Base de données** : MySQL (MySql.Data 8.0.33)
- **Traitement Excel** : EPPlus 8.2.1
- **Configuration** : JSON (Newtonsoft.Json)
- **Architecture** : Pattern MVC, gestion d'état partagé

## Fonctionnalités principales

### Interface utilisateur

- Développement d'une interface graphique en deux étapes (sélection de modèle XML puis import Excel)
- Implémentation d'une grille de données éditable avec validation en temps réel
- Gestion de la sélection visuelle et du feedback utilisateur (codage couleur des erreurs)
- Intégration d'indicateurs de progression et de popups d'information
- Optimisation de l'expérience utilisateur avec validation visuelle immédiate

### Validation et contrôle de données

- Système de validation basé sur des modèles XML configurables (sans modification du code)
- Validation en temps réel des types de données (string, number, date, bool, double, decimal)
- Contrôle des contraintes (nullable, maxLength, format de date)
- Affichage visuel des erreurs avec messages détaillés et localisation précise
- Validation automatique lors de la modification des cellules

### Intégration base de données

- Connexion et gestion de transactions MySQL
- Exécution dynamique de scripts SQL (INSERT/UPDATE) depuis les modèles XML
- Système de vérification préalable avec scripts SQL personnalisables
- Gestion robuste des erreurs de connexion et de requêtes
- Configuration externalisée de la connexion via fichiers JSON

### Architecture et design

- Pattern de gestion de données partagées entre formulaires (XmlDataManager)
- Utilisation de la réflexion pour l'accès dynamique aux propriétés
- Gestion de fichiers temporaires et de ressources
- Configuration externalisée via fichiers JSON
- Séparation des responsabilités (validation, traitement, persistance)

## Compétences techniques démontrées

### Développement d'applications desktop

- Création d'interfaces utilisateur complexes avec DevExpress GridControl
- Gestion d'événements et synchronisation UI (Timers, Invoke)
- Implémentation de workflows multi-formulaires

### Traitement de données

- Lecture/écriture de fichiers XML avec validation de schéma
- Traitement de fichiers Excel (EPPlus) avec mapping dynamique
- Parsing et transformation de données structurées

### Base de données

- Connexion MySQL avec gestion de pool de connexions
- Exécution de requêtes SQL dynamiques
- Gestion de transactions et rollback en cas d'erreur

### Validation et qualité

- Implémentation de règles métier configurables
- Validation en temps réel avec feedback immédiat
- Gestion des cas limites et erreurs utilisateur

### Architecture logicielle

- Design patterns (Singleton pour XmlDataManager)
- Séparation des responsabilités
- Gestion d'état partagé entre composants
- Configuration externalisée

## Résultats et impact

- ✅ Plugin fonctionnel permettant l'import automatisé de données Excel vers MySQL
- ✅ Système de validation configurable via XML sans modification du code source
- ✅ Interface utilisateur intuitive avec feedback visuel en temps réel
- ✅ Gestion robuste des erreurs et des cas limites
- ✅ Réduction du temps d'import de données de plusieurs heures à quelques minutes
- ✅ Amélioration de la qualité des données grâce à la validation automatique

## Points forts du projet

- **Flexibilité** : Configuration via XML permettant d'adapter le plugin à différents types de données sans recompilation
- **Robustesse** : Validation complète des données avec gestion d'erreurs exhaustive
- **Expérience utilisateur** : Interface intuitive avec feedback visuel immédiat
- **Maintenabilité** : Architecture modulaire facilitant l'évolution et la maintenance
