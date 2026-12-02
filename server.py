# server.py
# Le serveur MCP ExcelVbaMcp : il déclare les outils que Claude Code peut utiliser.
# Le travail réel avec Excel est fait dans excel.py.
#
# Important : jamais de print() ! La sortie standard sert au protocole MCP.
# Les messages de suivi vont dans excelmcp.log et sur stderr.

import asyncio
import json
import logging
import sys
from pathlib import Path

import pythoncom
from mcp.server.mcpserver import MCPServer

import excel


# Numéro de version du serveur : MAJEUR.MINEUR.CORRECTIF
#   CORRECTIF (1.0.1) : correction d'un défaut, rien de nouveau
#   MINEUR    (1.1.0) : nouvel outil ou nouvelle possibilité
#   MAJEUR    (2.0.0) : changement qui oblige à modifier son utilisation
VERSION = "1.0.0"


# ---------------------------------------------------------------------------
# Dossier du programme (à côté de l'exe une fois compilé)
# ---------------------------------------------------------------------------

if getattr(sys, "frozen", False):
    DOSSIER_PROGRAMME = Path(sys.executable).parent
else:
    DOSSIER_PROGRAMME = Path(__file__).parent


# ---------------------------------------------------------------------------
# Journal (excelmcp.log + stderr)
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.FileHandler(DOSSIER_PROGRAMME / "excelmcp.log", encoding="utf-8"),
        logging.StreamHandler(sys.stderr),
    ],
)
log = logging.getLogger("excelmcp")


# ---------------------------------------------------------------------------
# Réglages (config.json)
# ---------------------------------------------------------------------------

def lire_config():
    """Lit config.json. En cas de problème, garde des réglages prudents."""
    chemin = DOSSIER_PROGRAMME / "config.json"
    prudent = {"dossiers_autorises": [], "sauvegardes_a_garder": 20,
               "autoriser_macros": False, "delai_macro_secondes": 60}
    try:
        with open(chemin, encoding="utf-8") as fichier:
            config = json.load(fichier)
    except Exception as erreur:
        log.error("config.json illisible (%s) : réglages prudents utilisés.", erreur)
        return prudent
    prudent.update(config)
    return prudent


CONFIG = lire_config()
log.info("Réglages : %s", CONFIG)

# excel.py a besoin de connaître les dossiers autorisés et le nombre de sauvegardes à garder
excel.DOSSIERS_AUTORISES = CONFIG["dossiers_autorises"]
excel.SAUVEGARDES_A_GARDER = CONFIG["sauvegardes_a_garder"]

# Délai maximum d'un appel normal à Excel (en secondes)
DELAI_NORMAL = 60


# ---------------------------------------------------------------------------
# Envoi d'une fonction au thread Excel, avec gestion des erreurs
# ---------------------------------------------------------------------------

async def dans_excel(fonction, *args, delai=DELAI_NORMAL):
    """Lance fonction(*args) dans le thread Excel et renvoie son texte.
    Toute erreur est transformée en message lisible."""
    # Si Excel est bloqué depuis longtemps (macro arrêtée sur une MsgBox...), on le dit tout de suite
    occupe = excel.secondes_occupe()
    if occupe > 10:
        return (f"Excel est encore occupé par l'opération précédente (depuis {int(occupe)} s), "
                "par exemple une macro arrêtée sur une MsgBox. Fermez la boîte dans Excel, "
                "puis réessayez. Excel n'a pas été fermé.")
    future = excel.envoyer_au_thread_excel(fonction, *args)
    try:
        return await asyncio.wait_for(asyncio.wrap_future(future), delai)
    except excel.Refus as refus:
        log.info("Refus dans %s : %s", fonction.__name__, refus)
        return str(refus)
    except asyncio.TimeoutError:
        log.warning("Délai dépassé pour %s", fonction.__name__)
        return (f"Délai dépassé ({delai} s) : Excel ne répond pas. "
                "Une boîte de dialogue (par exemple une MsgBox d'une macro) est peut-être ouverte "
                "dans Excel : fermez-la vous-même. Excel n'a pas été fermé. "
                "Les outils suivants attendront qu'Excel soit de nouveau libre.")
    except pythoncom.com_error as erreur:
        log.warning("Erreur COM dans %s : %s", fonction.__name__, erreur)
        return excel.message_erreur_com(erreur)
    except Exception as erreur:
        log.exception("Erreur dans %s", fonction.__name__)
        return f"Erreur : {erreur}"


# ---------------------------------------------------------------------------
# Le serveur et ses outils
# ---------------------------------------------------------------------------

serveur = MCPServer(
    name="ExcelVbaMcp",
    version=VERSION,
    instructions=(
        "Pilote Excel et ses macros VBA sur ce PC. "
        "Commencer par excel_status. Les messages sont en français."
    ),
)


@serveur.tool()
async def excel_status() -> str:
    """État d'Excel : trouvé ou non, version, 64 bits, accès au projet VBA autorisé."""
    etat = await dans_excel(excel.etat_excel)
    return f"Serveur ExcelVbaMcp version {VERSION}\n\n{etat}"


@serveur.tool()
async def excel_list_workbooks() -> str:
    """Liste les classeurs ouverts : format, avec ou sans code VBA, ouvert par le serveur ou non."""
    return await dans_excel(excel.lister_classeurs)


@serveur.tool()
async def excel_open_workbook(chemin: str, lecture_seule: bool = False) -> str:
    """Ouvre un classeur (chemin complet, dans un dossier autorisé).
    La macro Workbook_Open n'est pas lancée à l'ouverture."""
    return await dans_excel(excel.ouvrir_classeur, chemin, lecture_seule)


@serveur.tool()
async def excel_create_workbook(chemin: str, confirm: bool = False) -> str:
    """Crée un nouveau classeur et l'enregistre en .xlsm (chemin complet, dossier autorisé).
    Si le fichier existe déjà, confirm=true est nécessaire pour l'écraser."""
    return await dans_excel(excel.creer_classeur, chemin, confirm)


@serveur.tool()
async def excel_save_workbook(classeur: str) -> str:
    """Enregistre un classeur ouvert (nom comme « Test.xlsm » ou chemin complet).
    Refusé si le classeur contient du VBA dans un format .xlsx."""
    return await dans_excel(excel.enregistrer_classeur, classeur)


@serveur.tool()
async def excel_save_workbook_as(classeur: str, chemin: str, confirm: bool = False) -> str:
    """Enregistre un classeur sous un nouveau nom. Le format vient de l'extension
    (.xlsm, .xlsx, .xlsb, .xls). Jamais de VBA en .xlsx.
    Si le fichier existe déjà, confirm=true est nécessaire pour l'écraser."""
    return await dans_excel(excel.enregistrer_classeur_sous, classeur, chemin, confirm)


@serveur.tool()
async def excel_close_workbook(classeur: str, confirm: bool = False) -> str:
    """Ferme un classeur ouvert ou créé par le serveur (jamais un classeur ouvert par l'utilisateur).
    S'il a des modifications non enregistrées, confirm=true ferme SANS enregistrer."""
    return await dans_excel(excel.fermer_classeur, classeur, confirm)


@serveur.tool()
async def excel_read_range(classeur: str, feuille: str | None = None, plage: str | None = None,
                           formules: bool = False) -> str:
    """Lit des cellules d'un classeur ouvert.
    feuille : nom de la feuille (par défaut la première). plage : par exemple « A1:D10 »
    (par défaut toute la zone remplie). formules=true affiche les formules au lieu des valeurs."""
    return await dans_excel(excel.lire_plage, classeur, feuille, plage, formules)


@serveur.tool()
async def excel_write_range(classeur: str, feuille: str, cellule_depart: str,
                            valeurs: list[list[str | int | float | bool | None]],
                            confirm: bool = False) -> str:
    """Écrit un tableau de valeurs à partir d'une cellule (ex. « A1 »).
    valeurs : liste de lignes, par exemple [["Nom", "Âge"], ["Paul", 30]].
    Un texte qui commence par « = » devient une formule (en anglais : =SUM(A1:A3)).
    Si des cellules non vides seraient écrasées, confirm=true est nécessaire.
    Copie de sauvegarde avant l'écriture ; le classeur n'est pas enregistré automatiquement."""
    return await dans_excel(excel.ecrire_plage, classeur, feuille, cellule_depart, valeurs, confirm)


# --- Outils VBA en lecture -------------------------------------------------

@serveur.tool()
async def vba_list_modules(classeur: str) -> str:
    """Liste les modules VBA du classeur avec leur type
    (standard, classe, UserForm, document) et leur nombre de lignes."""
    return await dans_excel(excel.lister_modules, classeur)


@serveur.tool()
async def vba_read_module(classeur: str, module: str,
                          ligne_debut: int | None = None, ligne_fin: int | None = None) -> str:
    """Lit le code d'un module avec les numéros de ligne.
    ligne_debut et ligne_fin (facultatifs) limitent la lecture à une partie du module."""
    return await dans_excel(excel.lire_module, classeur, module, ligne_debut, ligne_fin)


@serveur.tool()
async def vba_list_procedures(classeur: str, module: str) -> str:
    """Liste les Sub, Function et Property d'un module, avec leurs lignes de début et de fin."""
    return await dans_excel(excel.lister_procedures, classeur, module)


@serveur.tool()
async def vba_search_code(classeur: str, texte: str, respecter_casse: bool = False) -> str:
    """Cherche un texte dans tous les modules du projet VBA.
    Renvoie le module, le numéro de ligne et la procédure de chaque résultat."""
    return await dans_excel(excel.chercher_code, classeur, texte, respecter_casse)


@serveur.tool()
async def vba_export_modules(classeur: str, dossier: str,
                             modules: list[str] | None = None, confirm: bool = False) -> str:
    """Exporte des modules en fichiers .bas (standard), .cls (classe, document) ou .frm (UserForm)
    dans un dossier autorisé. Sans liste de modules : tous les modules qui contiennent du code.
    Si des fichiers existent déjà, confirm=true est nécessaire pour les écraser."""
    return await dans_excel(excel.exporter_modules, classeur, dossier, modules, confirm)


# --- Outils VBA en écriture ------------------------------------------------
# Avant chaque modification : copie de sauvegarde dans _sauvegardes (à côté du classeur).
# Le classeur n'est jamais enregistré automatiquement.

@serveur.tool()
async def vba_create_module(classeur: str, nom: str, genre: str = "standard", code: str = "") -> str:
    """Crée un module VBA : genre « standard » ou « classe ». code (facultatif) : code de départ.
    Le code écrit doit être compatible 64 bits (Declare PtrSafe, LongPtr)."""
    return await dans_excel(excel.creer_module, classeur, nom, genre, code)


@serveur.tool()
async def vba_write_module(classeur: str, module: str, code: str, confirm: bool = False) -> str:
    """Remplace TOUT le code d'un module (confirm=true obligatoire).
    Pour une seule procédure, préférer vba_write_procedure.
    Le code écrit doit être compatible 64 bits (Declare PtrSafe, LongPtr)."""
    return await dans_excel(excel.ecrire_module, classeur, module, code, confirm)


@serveur.tool()
async def vba_write_procedure(classeur: str, module: str, code: str) -> str:
    """Remplace une procédure (même nom et même genre : Sub, Function, Property Get...)
    ou l'ajoute à la fin du module si elle n'existe pas.
    code : la procédure complète, de « Sub Nom() » à « End Sub ».
    Le code écrit doit être compatible 64 bits (Declare PtrSafe, LongPtr)."""
    return await dans_excel(excel.ecrire_procedure, classeur, module, code)


@serveur.tool()
async def vba_delete_module(classeur: str, module: str, confirm: bool = False) -> str:
    """Supprime un module standard, de classe ou un UserForm (confirm=true obligatoire).
    Les modules de feuille et ThisWorkbook ne peuvent pas être supprimés."""
    return await dans_excel(excel.supprimer_module, classeur, module, confirm)


@serveur.tool()
async def vba_import_module(classeur: str, fichier: str, confirm: bool = False) -> str:
    """Importe un fichier .bas, .cls ou .frm (dans un dossier autorisé).
    Si un module du même nom existe, confirm=true le remplace."""
    return await dans_excel(excel.importer_module, classeur, fichier, confirm)


# --- Compilation, macros, 64 bits ------------------------------------------

@serveur.tool()
async def vba_compile(classeur: str) -> str:
    """Compile le projet VBA (commande « Compiler » de l'éditeur VBA).
    Résultat honnête : réussie, échec (message, module et ligne) ou non vérifiable."""
    return await dans_excel(excel.compiler_projet, classeur)


@serveur.tool()
async def vba_run_macro(classeur: str, macro: str,
                        arguments: list[str | int | float | bool] | None = None) -> str:
    """Lance une macro : « NomMacro » ou « Module.NomMacro », avec des arguments facultatifs.
    Refusé si config.json n'autorise pas les macros (autoriser_macros).
    Une erreur d'exécution est lue et arrêtée (bouton « Fin ») ; une MsgBox bloque jusqu'au délai."""
    if not CONFIG["autoriser_macros"]:
        return ("Refusé : le lancement de macros n'est pas autorisé. "
                "Pour l'autoriser, mettez \"autoriser_macros\": true dans config.json "
                "puis redémarrez le serveur.")
    return await dans_excel(excel.lancer_macro, classeur, macro, arguments,
                            delai=CONFIG["delai_macro_secondes"])


@serveur.tool()
async def vba_check_64bit(classeur: str) -> str:
    """Signale le code VBA non compatible 64 bits : Declare sans PtrSafe,
    handles ou pointeurs déclarés As Long au lieu de LongPtr, contrôles MSCOMCTL."""
    return await dans_excel(excel.verifier_64bits, classeur)


# ---------------------------------------------------------------------------
# Démarrage
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    log.info("Démarrage du serveur ExcelVbaMcp version %s (stdio).", VERSION)
    serveur.run("stdio")
