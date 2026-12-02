# ExcelVbaMcp

**Version 1.0.0**

Serveur MCP qui permet à Claude Code (ou opencode) de piloter **Excel** et ses **macros VBA**
sur un PC Windows avec Excel 64 bits.

## Installation rapide (sans Python)

1. Dans la page **Releases** de ce dépôt, téléchargez `ExcelVbaMcp-1.0.0.zip`.
2. Avant de le décompresser : clic droit sur le zip > **Propriétés** > cochez **Débloquer** > OK
   (sinon Windows affiche un avertissement à chaque double-clic sur un fichier `.bat`).
3. Décompressez-le, lisez `Configurer_Excel.txt`, puis double-cliquez sur
   `Installer_Claude_Code.bat` et/ou `Installer_Opencode.bat`.
4. Ajoutez vos dossiers de travail dans `config.json` (voir plus bas), puis redémarrez
   Claude Code ou opencode.

Pour compiler vous-même à partir du code source, il faut Python 3 (64 bits) : voir ci-dessous.

## Utilisation : tout se fait par double-clic

| Fichier | Rôle |
|---|---|
| `Compiler.bat` | Compile le programme autonome (sans le code source) dans le dossier `Distribution\` |
| `Installer_Claude_Code.bat` | Installe le serveur dans Claude Code (tous les projets) |
| `Desinstaller_Claude_Code.bat` | Le désinstalle de Claude Code |
| `Installer_Opencode.bat` | Installe le serveur dans opencode |
| `Desinstaller_Opencode.bat` | Le désinstalle d'opencode |
| `Configurer_Excel.txt` | Comment installer et configurer Excel (à lire en premier) |

**Ordre :** lire `Configurer_Excel.txt` → `Compiler.bat` → `Installer_Claude_Code.bat` et/ou
`Installer_Opencode.bat` → redémarrer Claude Code ou opencode.

## Ce que font ces fichiers

- **Compiler** crée `Distribution\` : le programme (`ExcelVbaMcp\ExcelVbaMcp.exe`), les 4 fichiers
  d'installation et `Configurer_Excel.txt`. Ce dossier peut être donné à quelqu'un : il n'a besoin
  ni de Python ni du code source. La première fois, l'environnement Python `.venv` est créé tout seul.
- **Installer** copie le programme compilé dans `%LOCALAPPDATA%\Programs\ExcelVbaMcp` et le
  déclare dans Claude Code ou opencode. C'est cette copie installée qui est utilisée, jamais
  la version en développement : on peut donc recompiler à tout moment.
  Pour une mise à jour : `Compiler.bat` puis de nouveau `Installer_...bat` (les réglages sont gardés).
- **Désinstaller** retire la déclaration. Le programme installé est supprimé quand plus aucun
  des deux outils ne s'en sert.

Les fichiers `.bat` appellent `build.ps1` (compilation) et `installation.ps1` (installation) :
ne pas lancer ces deux scripts directement.

## Réglages : `config.json`

Le serveur installé lit `%LOCALAPPDATA%\Programs\ExcelVbaMcp\config.json`
(détails dans `Configurer_Excel.txt`). Le `config.json` de ce dossier sert de modèle à la
première installation.

| Réglage | Rôle |
|---|---|
| `dossiers_autorises` | Seuls dossiers où le serveur peut ouvrir, créer, enregistrer ou modifier |
| `sauvegardes_a_garder` | Copies gardées par classeur dans `_sauvegardes` (0 = toutes) |
| `autoriser_macros` | `true` pour permettre `vba_run_macro` (par défaut `false`) |
| `delai_macro_secondes` | Temps maximum d'une macro avant de signaler un blocage |

## Les outils (22)

- **Excel** : `excel_status`, `excel_list_workbooks`, `excel_open_workbook`,
  `excel_create_workbook`, `excel_save_workbook`, `excel_save_workbook_as`, `excel_close_workbook`
- **Cellules** : `excel_read_range`, `excel_write_range`
- **VBA en lecture** : `vba_list_modules`, `vba_read_module`, `vba_list_procedures`,
  `vba_search_code`, `vba_export_modules`
- **VBA en écriture** : `vba_create_module`, `vba_write_module`, `vba_write_procedure`,
  `vba_delete_module`, `vba_import_module`
- **Contrôle** : `vba_compile`, `vba_run_macro`, `vba_check_64bit`

## Pour le développement

- Code : `server.py` (les outils), `excel.py` (Excel et VBA).
- Tests : scripts dans `essais\` (client MCP de test : `essais\client_test.py`).
- Journal du serveur installé : `excelmcp.log`, à côté de l'exe installé.
- Numéro de version : la constante `VERSION` en haut de `server.py`. Il est affiché par
  `excel_status`.

## Versions

| Version | Date | Changements |
|---|---|---|
| 1.0.0 | 2026-12-02 | Première version publiée : 22 outils, installation par double-clic dans Claude Code et opencode |
