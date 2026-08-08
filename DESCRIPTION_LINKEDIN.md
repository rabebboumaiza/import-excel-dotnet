# Plugin d'import Excel pour ERP - Version LinkedIn

## Résumé
Développement d'un plugin d'import de données Excel vers MySQL pour le système ERP AtooERP. Le plugin permet l'importation automatisée et validée de données via des modèles XML configurables, offrant une solution flexible et robuste pour l'intégration de données.

## Technologies et outils
- **Langage** : C# (.NET Framework 4.7.2)
- **Interface** : Windows Forms avec DevExpress v22.2
- **Base de données** : MySQL
- **Bibliothèques** : EPPlus (traitement Excel), Newtonsoft.Json (configuration)

## Points clés
✅ **Interface utilisateur intuitive** : Développement d'une interface en deux étapes permettant la sélection de modèles XML puis l'import Excel avec validation en temps réel

✅ **Système de validation configurable** : Implémentation d'un moteur de validation basé sur XML supportant différents types de données (string, number, date, bool, double, decimal) avec contrôle des contraintes (nullable, maxLength)

✅ **Intégration base de données** : Connexion MySQL avec exécution dynamique de scripts SQL (INSERT/UPDATE) et système de vérification préalable

✅ **Architecture modulaire** : Pattern de gestion de données partagées, configuration externalisée, gestion robuste des erreurs

## Résultat
Plugin fonctionnel permettant l'import automatisé de données Excel vers MySQL avec validation configurable sans modification du code, améliorant significativement l'efficacité du processus d'importation de données.

