# Plugin d'import Excel pour ERP - Portfolio

## Vue d'ensemble
Plugin développé en C# pour le système ERP AtooERP permettant l'importation automatisée de données Excel vers MySQL avec validation configurable via modèles XML.

## Défi
Créer une solution flexible permettant l'import de données Excel avec validation personnalisable sans modification du code source, tout en offrant une expérience utilisateur intuitive.

## Solution développée

### Architecture
- **Interface utilisateur** : Windows Forms avec DevExpress pour une expérience utilisateur moderne
- **Validation** : Système basé sur modèles XML configurables
- **Base de données** : Intégration MySQL avec exécution dynamique de scripts SQL
- **Configuration** : Externalisation via fichiers JSON

### Fonctionnalités clés
1. **Workflow en deux étapes**
   - Sélection et validation de modèles XML
   - Import et édition de fichiers Excel

2. **Validation en temps réel**
   - Vérification des types de données
   - Contrôle des contraintes (nullable, maxLength)
   - Feedback visuel immédiat (cellules invalides en rouge)

3. **Intégration base de données**
   - Exécution de scripts SQL personnalisables
   - Système de vérification préalable
   - Gestion robuste des erreurs

## Technologies utilisées
- C# (.NET Framework 4.7.2)
- Windows Forms / DevExpress v22.2
- MySQL (MySql.Data 8.0.33)
- EPPlus 8.2.1
- XML / JSON

## Compétences démontrées
- Développement d'interfaces utilisateur complexes
- Traitement de fichiers (Excel, XML)
- Intégration base de données MySQL
- Implémentation de systèmes de validation
- Architecture logicielle modulaire

## Résultats
- Plugin fonctionnel et opérationnel
- Réduction significative du temps d'importation de données
- Système de validation flexible et extensible
- Interface utilisateur intuitive avec feedback en temps réel

