# Développeuse web PHP & .NET
*Systematic ERP*

---

## Extranet B2B et synchronisation ERP — Central Med Distribution

Plateforme pour partenaires (pharmacies, grossistes) : commandes en ligne, retours, sync automatique vers l’ERP. Extranet : catalogue, panier, commandes, BL/factures, paiements, retours ; admin : comptes, sync produits ERP ↔ site. Service Windows : récupération commandes/retours via API WordPress → MySQL → extranet ; doublons, logs, validation.

**Technos :** PHP, WordPress, MySQL, API REST ; C#, .NET, MySQL, HTTP/JSON  
**Réalisations :** Extranet (partenaires + admin) ; service OrderSyncService (sync, validation, logs).  
**Compétences :** Full-stack (PHP + C#) | API REST | Intégration ERP | Service Windows

---

## Application MDT_GUEST

Gestion des demandes de visite (AtooERP) : Google Sheets → grille (tri, statut), Accept/Reject avec création invités (Booking), MAJ Sheets, envoi d’emails. Config JSON.

**Technos :** C# .NET 4.7.2 | WinForms | DevExpress | Google Sheets API | MySQL | JSON  
**Réalisations :** Sync Sheets → grille (async, validation) ; Accept/Reject → guest/roommate, MAJ feuille, emails templates.  
**Compétences :** WinForms | DevExpress | Google Sheets API | Intégration ERP | Async/await

---

## Plugin d'import Excel

Import Excel → MySQL (AtooERP) : modèle XML, grille avec validation (types, doublons), scripts SQL configurables. Config JSON. Import automatisé ; réduction du temps d’import et qualité des données.

**Technos :** C# .NET 4.7.2 | WinForms | DevExpress | MySQL | EPPlus | XML | JSON  
**Réalisations :** Interface 2 étapes (XML puis grille Excel) ; validation temps réel, doublons ; table temporaire, scripts SQL (INSERT/UPDATE).  
**Compétences :** WinForms | Excel/XML | MySQL | Validation de données | Architecture logicielle

---

## MDEU Group Sync

Sync des IDs candidatures (AtooERP ↔ dossiers XML) : réservations sans application_id, appariement email puis prénom/nom (Levenshtein), MAJ MySQL, import SAM_DOC, check-in/check-out. Réduction doublons, gain de temps rattachement.

**Technos :** C# .NET 4.7.2 | WinForms | DevExpress | MySQL | XML | AtooERP | SAM_DOC  
**Réalisations :** Grille réservations (filtres dates, marquage ID trouvé) ; indexation XML ; appariement multi-critères ; MAJ booking_* ; import documents.  
**Compétences :** WinForms | MySQL | XML | Recherche floue / matching | Intégration ERP
