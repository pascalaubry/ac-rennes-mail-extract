# ac-rennes-mail-extract changelog

## Version 1.3.0 (2026-12-17)

- Instrument de recherche EAD 2002 de chaque boîte (`<compte>-AAAAMMJJ.xml`), fonds décrit par son adresse mél
- Version CSV de chaque index XLSX (UTF-8 avec BOM, séparateur point-virgule)

## Version 1.2.1 (2026-12-17)

- Date du traitement ajoutée à la fin du nom du dossier de sortie et de tous ses fichiers (`<compte>-AAAAMMJJ`)

## Version 1.2.0 (2026-12-16)

- Écriture des messages directement dans les archives ZIP annuelles (plus de fichiers `.eml` intermédiaires sur le disque)
- Date des messages appliquée aux fichiers `.eml` des archives ZIP
- Noms de dossiers et de fichiers compatibles Windows (noms réservés, longueur des chemins limitée à 180 caractères dans les ZIP)
- Index XLSX enrichi : vraie date Excel, filtres, largeurs de colonnes, nouvelles colonnes `size`, `attachments`, `message_id`, `duplicate_of` et `zip`
- Repérage des doublons (même `Message-ID`)
- Version PDF de chaque index XLSX
- Bilan final détaillé par année et journal `<compte>.log` des anomalies
- Comptage des pièces jointes « inline » (images, fichiers sans en-tête `attachment`)
- Vérification de l'intégrité des archives ZIP en fin de traitement et fichier `<compte>.sha256` des empreintes SHA-256 des fichiers produits (et colonne `sha256` de chaque message dans les index)
- Option `--check` pour vérifier, avec les empreintes, les fichiers produits de tous les comptes
- Traitement interrompu signalé dans le journal et par un fichier `TRAITEMENT-INCOMPLET.txt`
- Impossible de lancer deux traitements de la même archive en même temps
- Barre de progression et temps restant fiables jusqu'à la fin du traitement
- Écriture des index PDF environ 3 fois plus rapide
- Python 3.14 et mise à jour des dépendances

## Version 1.1.0 (2026-09-11)

- Demande des années à traiter
- Sorties au format XLSX au lieu de CSV
- Production d'un fichier XLSX par année (en plus du fichier global)
- Renommage des fichiers d'archives produits
- Fermeture propre du programme pour s'exécuter hors interpréteur de commande

## Version 1.0.0 (2026-09-10)

Version initiale
