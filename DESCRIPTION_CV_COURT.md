# Plugin d'import Excel - Version CV courte

## Description

Développement d'un plugin d'import de données Excel vers MySQL pour l'ERP AtooERP, avec validation configurable via modèles XML. Interface en deux étapes : choix du modèle XML (grille des fichiers d'un dossier) puis chargement Excel, mapping des colonnes, validation en temps réel et exécution des scripts SQL définis dans le XML. Configuration (base, serveur, chemin XML, identifiants) externalisée en JSON.

## Technologies	

C# (.NET Framework 4.7.2) | Windows Forms | DevExpress v22.2 | MySQL (MySql.Data 8.0.33) | EPPlus 8.2.1 | XML | JSON | Newtonsoft.Json

## Réalisations principales

- **Interface utilisateur** : Formulaire 1 — grille des modèles XML d'un dossier (sélection puis import) ; Formulaire 2 — grille éditable des données Excel (DevExpress GridControl), boutons Upload, Valider contraintes, Exécuter, Export Excel
- **Validation de données** : Validation de la structure XML (Form1) ; validation en temps réel en grille (types, nullable, maxlength, formats) et détection des doublons (ligne entière ou par colonne) selon le modèle XML ; vérifications SQL optionnelles avant exécution (scriptaverifier)
- **Intégration base de données** : Connexion MySQL via config.json ; création d'une table temporaire à partir des données Excel ; exécution des scripts SQL du XML (scriptaexecuter avec placeholder {temp_table}, INSERT/UPDATE)
- **Architecture** : Classe statique XmlDataManager pour partage du modèle XML entre les deux formulaires ; configuration JSON ; héritage AtooERP (deskTopModelFormState) pour intégration au poste de travail
- **Gestion d'erreurs** : Feedback visuel (cellules invalides, lignes dupliquées), messages détaillés, blocage de l'exécution tant que des erreurs de validation sont présentes

## Compétences techniques

Développement Windows Forms | Traitement Excel/XML | Base de données MySQL | Validation de données | Architecture logicielle | Design Patterns | Gestion d'état partagé

## Résultats

- Import automatisé Excel → MySQL avec modèles XML réutilisables et scripts SQL configurables
- Réduction du temps d'import et amélioration de la qualité des données grâce à la validation et à la détection des doublons
- Interface en deux étapes avec feedback visuel en temps réel et export possible des données corrigées vers Excel
