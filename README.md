    TP AUDIT SCAN 

TP AUDIT SCAN est une application desktop robuste développée en Python pour l'analyse automatisée de documents (PDF, DOCX, TXT). Elle permet de détecter des mots-clés suspects liés à des fraudes potentielles (paiements frauduleux, urgences suspectes, termes légaux sensibles) et génère des rapports d'audit ultra-détaillés au format Excel.

    Caractéristiques principales

Analyse Multiformat : Supporte nativement les fichiers .pdf, .docx, et .txt.

Détection Intelligente : Recherche automatique de patterns suspects basés sur 3 catégories (Paiement, Urgence, Légal).

Rapports Standardisés : Génération d'un fichier Excel (Rapport_Audit_Global.xlsx) avec un formatage automatique des colonnes (largeur fixe de 120 unités) pour une lisibilité maximale

Système d'Archivage : Copie automatique de chaque fichier analysé dans un dossier sécurisé storage/.

Journalisation (Logs) : Suivi complet de toutes les actions utilisateur et erreurs système dans un fichier log quotidien

Interface Moderne : UI sombre (Dark Mode) réalisée avec CustomTkinter


    Utilisation

Analyser : Cliquez sur le bouton "ANALYSER" et sélectionnez un ou plusieurs documents.

Traitement : L'application scanne le contenu, identifie les paragraphes compromettants et archive le fichier

Résultats : * Consultez le Rapport Excel pour une vue d'ensemble tabulaire

Ouvrez les Archives pour retrouver les copies des fichiers sources.

Vérifiez les Logs en cas de besoin de traçabilité technique.


    Structure du Projet

scanner_app.py : Code source principal de l'application

storage : Répertoire contenant les copies des documents audités.

audit_log_YYYY-MM-DD.log : Journaux d'activité quotidiens

Rapport_Audit_Global.xlsx : Base de données de tous les audits effectués.
