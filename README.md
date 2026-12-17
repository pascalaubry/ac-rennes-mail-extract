# ac-rennes-mail-extract

`ac-rennes-mail-extract` permet l'extraction d'une archive de boîte aux lettres 
de l'Académie de Rennes (export Oracle / Sun Java System Messaging Server) vers 
une arborescence de fichiers `.eml` classés par année, accompagnée d'un index 
des messages (CSV, Excel `.xlsx` et PDF) — en vue d'un archivage pérenne
(contexte SSI / archivage).

## Documentation utilisateur

### Prérequis

Windows 11.

### Installation

1. Récupérer le dernier exécutable sur https://github.com/pascalaubry/ac-rennes-mail-extract/releases (`ac-rennes-mail-extract-x.y.z.exe`) ;
2. L'installer dans un répertoire dédié (par exemple `mail_extract`).

### Utilisation

1. Récupérer la boite à lettres à archiver auprès des responsables de la messagerie ;
2. La déposer dans le répertoire `mail_extract/archives`.
3. Lancer le programme

```
ac-rennes-mail-extract-x.y.z.exe
```

### Fonctionnement

S'il n'y a qu'une archive dans `archives/`, elle est traitée directement.
S'il y en a plusieurs, un menu propose de choisir.

Une fois l'archive choisie, un menu demande quelles années traiter :

1. toutes les années passées jusqu'à l'année en cours : premier archivage,
   complet, de la boite d'une personne ayant quitté le rectorat ;
2. toutes les années passées jusqu'à l'année précédente (donc sans l'année
   en cours) : premier archivage d'une boite, avant un archivage manuel les
   années suivantes ;
3. l'année précédente seulement : archivage annuel d'une boite déjà archivée
   l'année précédente.

Les messages sans date exploitable sont toujours traités, quel que soit ce choix.

Une barre de progression s'affiche (pourcentage calculé sur la taille
compressée, estimation du temps restant, nombre de messages traités).
Les messages sont écrits directement dans les archives ZIP annuelles : aucun
fichier `.eml` n'est posé sur le disque pendant le traitement.

En fin de traitement, un bilan s'affiche : durée, nombre de messages et taille
du ZIP par année, messages sans date, messages ignorés, doublons, noms de
fichiers raccourcis et nombre d'anomalies.
`Ctrl-C` interrompt proprement le traitement.

> Tous les noms produits dans `output/` se terminent par la date du traitement
> (`-<AAAAMMJJ>`) : un traitement d'un autre jour ne remplace donc pas les
> sorties précédentes, qui restent à côté. Relancer le traitement **le même
> jour efface** d'abord `tmp/<compte>/` et `output/<compte>-<AAAAMMJJ>/` puis
> recommence de zéro (`<compte>` = nom de l'archive sans extension).
>
> Si le traitement est interrompu (`Ctrl-C`, disque plein, erreur…), les
> fichiers déjà écrits restent lisibles mais sont incomplets : le journal se
> termine par « Traitement interrompu » et un fichier
> `output/<compte>-<AAAAMMJJ>/TRAITEMENT-INCOMPLET-<AAAAMMJJ>.txt` le signale. Il suffit de relancer
> le traitement, qui repart de zéro.
>
> Un seul traitement d'une même archive peut tourner à la fois : un second
> lancement s'arrête avec le message « Un traitement de <compte> est déjà en
> cours » (verrou `tmp/<compte>.lock`). Si un fichier de `tmp/` ou de `output/`
> ne peut pas être supprimé (fichier ouvert, synchronisation…), le programme
> le signale et propose de réessayer.

Les options suivantes sont disponibles :

| Option           | Défaut       | Rôle                                                       |
|------------------|--------------|------------------------------------------------------------|
| `--archives-dir` | `./archives` | Dossier contenant l'archive `<compte>.tgz`.                |
| `--tmp-dir`      | `./tmp`      | Dossier d'extraction temporaire (vidé en fin de course).   |
| `--output-dir`   | `./output`   | Dossier contenant les fichiers à archiver.                 |
| `--limit N`      | (aucune)     | S'arrêter après `N` messages (tests). `0` = pas de limite. |
| `--check`        |              | Vérifier les fichiers produits (voir plus bas).            |
| `-h`, `--help`   |              | Aide.                                                      |

Exemple :

```
ac-rennes-mail-extract-x.y.z.exe --output-dir D:\archivage\sortie --limit 10000
```

### Résultat produit

Le résultat du programme se présente sous cette hiérarchie de dossier et
fichiers, où `<AAAAMMJJ>` est la date du traitement (par exemple `20261217`).

```
output/
└── <compte>-<AAAAMMJJ>/
    ├── <compte>-<AAAAMMJJ>.log           ← journal : anomalies et bilan du traitement
    ├── <compte>-<AAAAMMJJ>.sha256        ← empreintes SHA-256 de tous les fichiers ci-dessous
    ├── <compte>-<AAAAMMJJ>.csv           ← index global (tous les messages), format pérenne
    ├── <compte>-<AAAAMMJJ>.xlsx          ← le même index, pour Excel
    ├── <compte>-<AAAAMMJJ>.pdf           ← le même index, en PDF
    ├── <compte>-<AAAAMMJJ>.xml           ← instrument de recherche EAD 2002
    ├── <compte>-2018-<AAAAMMJJ>.csv      ← index de l'année 2018 uniquement
    ├── <compte>-2018-<AAAAMMJJ>.xlsx
    ├── <compte>-2018-<AAAAMMJJ>.pdf
    ├── <compte>-2018-<AAAAMMJJ>.zip      ← contient 2018/<hiérarchie de dossiers>/*.eml
    ├── <compte>-2019-<AAAAMMJJ>.csv
    ├── <compte>-2019-<AAAAMMJJ>.xlsx
    ├── <compte>-2019-<AAAAMMJJ>.pdf
    ├── <compte>-2019-<AAAAMMJJ>.zip
    ├── <compte>-unknown-<AAAAMMJJ>.csv   ← messages sans date exploitable
    ├── <compte>-unknown-<AAAAMMJJ>.xlsx
    ├── <compte>-unknown-<AAAAMMJJ>.pdf
    └── <compte>-unknown-<AAAAMMJJ>.zip
```

Les fichiers des archives par année sont organisés de la manière suivante :
- `<année>/<hiérarchie du dossier de messagerie>/<AAAAMMJJ-HHMMSS>_<sujet>.eml`.

En cas de conflit de nom (même sujet et même date, sans tenir compte des
majuscules), les fichiers sont suffixés `_1`, `_2`, …

Les fichiers portent la date du message (ou la date du traitement si elle est
inconnue, et le 1er janvier 1980 pour les messages plus anciens, limite du
format ZIP).

Pour rester utilisables sous Windows :
- les noms de dossiers réservés (`CON`, `NUL`, `AUX`, `COM1`…) sont préfixés
  par `_`, et les points ou espaces en fin de nom sont retirés ;
- le sujet est raccourci si besoin pour que le chemin dans le ZIP ne dépasse
  pas 180 caractères (il reste ainsi environ 80 caractères pour le dossier
  de décompression).

En fin de traitement, chaque archive ZIP est relue en entier pour vérifier
son intégrité (le résultat figure dans le bilan, et le programme se termine
en erreur si une archive est défectueuse). Le fichier `<compte>-<AAAAMMJJ>.sha256` donne
ensuite l'empreinte SHA-256 de chaque fichier produit (ZIP, CSV, XLSX, PDF, journal),
au format de `sha256sum` (instrument de recherche EAD compris). Pour vérifier plus tard que les fichiers n'ont pas
été modifiés :

```
ac-rennes-mail-extract-x.y.z.exe --check
```

contrôle tous les comptes du dossier de sortie (`--output-dir` pour en
désigner un autre) et signale, pour chacun, les fichiers modifiés, absents ou
non répertoriés, ainsi que les comptes sans fichier `<compte>-<AAAAMMJJ>.sha256`
(traitement interrompu). Le programme se termine en erreur si un compte n'est
pas intact. Sans le programme, sous Windows :

```
Get-FileHash -Algorithm SHA256 <compte>-2019-<AAAAMMJJ>.zip
```

et comparer avec la ligne correspondante de `<compte>-<AAAAMMJJ>.sha256` (ou
`sha256sum -c <compte>-<AAAAMMJJ>.sha256` sous Linux ou Git Bash). Une copie de
`<compte>-<AAAAMMJJ>.sha256` conservée ailleurs protège aussi contre la modification
simultanée d'un fichier et de son empreinte. L'empreinte de
chaque message (colonne `sha256` des classeurs) permet le même contrôle pour
un `.eml` extrait d'une archive.

Le journal `<compte>-<AAAAMMJJ>.log` (texte UTF-8, chemins relatifs au dossier du
programme) indique la version du programme,
l'archive, les années traitées, puis les anomalies rencontrées (messages sans
date, dossiers renommés pour Windows, fichiers de l'archive qui ne sont pas
au format mbox) et le bilan final.

Le classeur global `<compte>-<AAAAMMJJ>.xlsx` et les classeurs annuels
`<compte>-<année>-<AAAAMMJJ>.xlsx` (une feuille, ligne d'en-tête figée)
s'ouvrent directement dans Excel (ligne d'en-tête avec filtres) et contiennent une ligne par message. Les
classeurs annuels ont exactement les mêmes colonnes que l'index global, filtrées
sur l'année.

| Colonne             | Contenu                                                           |
|---------------------|-------------------------------------------------------------------|
| `year`              | Année du message (`AAAA`) ou `unknown`.                           |
| `folder`            | Hiérarchie du dossier de messagerie (ex. `Support/Applications`). |
| `date`              | Date du message (date Excel, heure du message ; vide si inconnue). |
| `subject`           | Sujet du message.                                                 |
| `from`              | Adresse de l'expéditeur.                                          |
| `to` / `cc` / `bcc` | Adresses des destinataires, séparées par des virgules.            |
| `size`              | Taille du message en octets.                                      |
| `attachments`       | Nombre de pièces jointes, images et fichiers « inline » compris.  |
| `message_id`        | Identifiant unique du message (`Message-ID`).                     |
| `duplicate_of`      | Pour un doublon, `<zip>/<chemin>` de la première occurrence.      |
| `zip`               | Nom de l'archive ZIP contenant le message.                        |
| `output_file`       | Chemin du `.eml` dans l'archive ZIP.                              |
| `sha256`            | Empreinte SHA-256 du `.eml` (absente des PDF).                    |

Chaque classeur est accompagné d'une version CSV (`<compte>-<AAAAMMJJ>.csv`,
`<compte>-<année>-<AAAAMMJJ>.csv`), la copie de l'index destinée à durer :
du texte brut, lisible par n'importe quel logiciel sans dépendre du format
Excel. Mêmes colonnes et mêmes lignes que le classeur, au format
[RFC 4180](https://www.rfc-editor.org/rfc/rfc4180), à part le séparateur :

- encodage UTF-8 avec BOM (marque en tête de fichier qui permet à Excel de
  reconnaître l'UTF-8), fins de ligne CRLF, ligne d'en-tête ;
- séparateur point-virgule (`;`, celui qu'attend un Excel réglé en
  français) ; une valeur contenant un point-virgule, un guillemet ou un
  saut de ligne est entourée de guillemets doubles (`"`), les guillemets
  qu'elle contient étant doublés (`""`) ;
- dates au format ISO 8601 `AAAA-MM-JJ HH:MM:SS` (vide si inconnue), nombres
  sans séparateur de milliers ;
- aucune valeur n'est coupée (une cellule Excel s'arrête à 32 767 caractères).

Un Excel réglé en français l'ouvre directement par un double-clic. Avec
d'autres réglages régionaux, passer par *Données > À partir d'un fichier
texte/CSV* (origine UTF-8, délimiteur point-virgule). Excel peut alors
interpréter certaines valeurs (dates, longs nombres) : le fichier, lui,
garde le texte exact.

Chaque classeur est aussi accompagné d'une version PDF (`<compte>-<AAAAMMJJ>.pdf`,
`<compte>-<année>-<AAAAMMJJ>.pdf`) : mêmes colonnes et mêmes lignes, une ligne par
message sur des pages A3 paysage, avec l'en-tête répété sur chaque page et la
numérotation des pages. Une valeur trop longue pour sa colonne y est coupée
et se termine par « … » ; le classeur Excel la garde en entier. La police
Arial de Windows est utilisée (Segoe UI Symbol pour les symboles).

L'instrument de recherche `<compte>-<AAAAMMJJ>.xml` décrit la boîte au format
[EAD 2002](https://www.loc.gov/ead/) (Encoded Archival Description, schéma
XML `urn:isbn:1-931666-22-9`), importable dans les logiciels d'archives :

- le **fonds** (`archdesc level="fonds"`) : la boîte, identifiée par
  `<compte>-<AAAAMMJJ>` (`unitid`) et intitulée « Messagerie électronique
  `<adresse>` » (`unittitle`, la même adresse que dans le titre), ses dates
  extrêmes, son volume (nombre de messages, taille), le service qui la
  conserve (`repository` : Archives Départementales d'Ille-et-Vilaine), l'origine du
  traitement (archive, version du programme, années traitées) et les index ;
- une **série** par année (`c level="series"`, plus « Messages sans date ») :
  ses dates, son volume, son archive ZIP (`dao`) et ses index ;
- un **dossier** par dossier de messagerie (`c level="file"`), imbriqués
  comme dans la messagerie, avec leurs dates, leur volume (sous-dossiers
  compris) et leur emplacement dans le ZIP (`physloc`).

Son titre (`titleproper`) est « Messagerie électronique `<adresse>`
`<années>` `<AAAAMMJJ>` » : l'adresse est celle qui revient le plus souvent
dans le champ `To` des messages, les années vont de la première à la
dernière (`2018-2025`, ou une seule année) et la date est celle du
traitement. L'identifiant de l'instrument de recherche (`eadid`) est
`ac-rennes-mail-<compte>-<AAAAMMJJ>` ; il porte le code ISIL des Archives
Départementales d'Ille-et-Vilaine, `FRAD035` (`mainagencycode`).

Les messages eux-mêmes ne sont pas décrits un à un dans l'instrument de
recherche : leur détail est dans les index CSV, XLSX et PDF.

### Format d'entrée attendu pour les archives

L'archive se décompresse en `store*/part*/<compte>.export/`. Dans ce dossier :

- chaque dossier de messagerie est **un fichier mbox** (`INBOX`, `Sent`, …),
  les messages étant séparés par des lignes `From <adresse> <date>` ;
- les sous-dossiers sont des **sous-répertoires** du même nom ;
- un fichier `<Nom>.msg` **non vide** contient les messages propres au dossier
  parent.

## Documentation développeur

### Prérequis

- **Python 3.14** ou plus récent.

### Installation

```
py -3.14 -m venv .venv-3.14
.venv-3.14\Scripts\activate
pip install -e .
```

### Utilisation

1. Placer l'archive à traiter dans le dossier `archives/`
   (`.tgz`, `.tar.gz` ou `.tar`). Exemple : `archives/paubry.tgz`.
2. Lancer l'application :

   ```
   python src\main.py
   ```

### Générer un exécutable autonome localement

```
pip install -e ".[build_exe]"
python src\build_exe.py
```

`src/build_exe.py` appelle PyInstaller (mode un seul fichier, console).

### Publier une nouvelle version en ligne

Créer un tag du nom de la version, par exemple :

```
git tag --file=RELEASE_NOTES.md 1.1.0
```

Puis pousser le tag sur le dépôt :

```
git push origin tag 1.1.0
```

La nouvelle version est disponible sur https://github.com/pascalaubry/ac-rennes-mail-extract/releases.

### Environnement de développement

```
pip install -e ".[lint]"
mypy src
ruff check
ruff format
```

### Tests

```
pip install -e ".[test]"
python -m pytest
```

Les tests (`tests/test_main.py`) portent sur le découpage des mbox, le
décodage des en-têtes, le filtrage des années, les noms compatibles Windows,
les archives ZIP (noms, dates, vérification), le verrou contre deux
exécutions simultanées et un traitement complet d'une petite archive fabriquée
pour l'occasion (ZIP, index, journal, empreintes). Ils n'utilisent ni
`archives/`, ni `tmp/`, ni `output/`.

`pyproject.toml` regroupe la configuration (`[tool.mypy]`, `[tool.ruff]`) et les
extras `lint`, `test` et `build_exe`.
