# excel.py
# Tout ce qui parle à Excel (et à son éditeur VBA) se trouve ici.
#
# Règles suivies (voir CLAUDE.md) :
#  - un seul thread pour tous les appels à Excel (le "thread Excel") ;
#  - win32com.client.dynamic.Dispatch uniquement (pas de gencache) ;
#  - les objets COM sont des variables locales : ils sont libérés à la fin
#    de chaque fonction, puis un ramasse-miettes est lancé après chaque appel.

import ctypes
import gc
import logging
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import pythoncom
import pywintypes
import win32api
import win32con
import win32gui
import win32process
from win32com.client import dynamic

log = logging.getLogger("excelmcp")

# Dossiers où le serveur a le droit de travailler (rempli par server.py depuis config.json)
DOSSIERS_AUTORISES = []

# Nombre de sauvegardes gardées par classeur dans _sauvegardes (réglé par server.py)
SAUVEGARDES_A_GARDER = 20

# Chemins complets (en minuscules) des classeurs ouverts ou créés par le serveur.
# Seuls ceux-là peuvent être fermés par le serveur.
CLASSEURS_DU_SERVEUR = set()

# Numéro de processus (PID) de l'Excel lancé par le serveur, ou None.
# Cet Excel-là est refermé quand plus aucun classeur n'y est ouvert.
PID_EXCEL_LANCE = None

# Extension -> code de format Excel pour SaveAs
FORMATS = {".xlsx": 51, ".xlsm": 52, ".xlsb": 50, ".xls": 56}

# Code de format Excel -> description lisible
NOMS_FORMATS = {
    51: "xlsx (sans macros)",
    52: "xlsm (avec macros)",
    50: "xlsb (binaire, macros possibles)",
    56: "xls (ancien format, macros possibles)",
    -4143: "xls (ancien format, macros possibles)",
    55: "xlam (complément)",
    53: "xltm (modèle avec macros)",
    54: "xltx (modèle sans macros)",
    6: "csv (texte)",
}

# Formats qui ne peuvent pas contenir de VBA
FORMATS_SANS_MACROS = {51, 54, 6}

# Type de module VBA (VBComponent.Type) -> description et extension d'export
TYPES_MODULES = {
    1: ("module standard", ".bas"),
    2: ("module de classe", ".cls"),
    3: ("UserForm", ".frm"),
    100: ("module de feuille ou ThisWorkbook", ".cls"),
}

# Début d'une procédure VBA : [Public|Private|Friend] [Static] Sub|Function|Property Get/Let/Set Nom
MOTIF_DEBUT_PROCEDURE = re.compile(
    r"^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+Get|Property\s+Let|Property\s+Set)\s+(\w+)",
    re.IGNORECASE,
)
# Fin d'une procédure : End Sub / End Function / End Property
MOTIF_FIN_PROCEDURE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.IGNORECASE)


class Refus(Exception):
    """Opération refusée par une règle du serveur. Le message est renvoyé tel quel."""


# Codes d'erreur COM utiles
ERREUR_EXCEL_OCCUPE = -2147418111      # RPC_E_CALL_REJECTED : Excel refuse l'appel
ERREUR_EXCEL_OCCUPE_2 = -2147417846    # RPC_E_SERVERCALL_RETRYLATER

MESSAGE_ACCES_VBA = (
    "L'accès au projet VBA est refusé par Excel. Pour l'autoriser (à faire vous-même) :\n"
    "Fichier > Options > Centre de gestion de la confidentialité > "
    "Paramètres du Centre de gestion de la confidentialité > Paramètres des macros > "
    "cocher « Accès approuvé au modèle d'objet du projet VBA »."
)

MESSAGE_EXCEL_INTROUVABLE = (
    "Excel n'a pas été trouvé.\n"
    "- Si Excel est ouvert : cliquez une fois dans une autre fenêtre "
    "(Excel n'est visible qu'après avoir perdu le focus une fois), puis réessayez.\n"
    "- Si le serveur tourne en administrateur et Excel non (ou l'inverse), "
    "Excel reste invisible : lancez les deux de la même façon."
)


# ---------------------------------------------------------------------------
# Le thread Excel
# ---------------------------------------------------------------------------

def _demarrer_thread_excel():
    """Exécuté une seule fois, au démarrage du thread Excel."""
    pythoncom.CoInitialize()
    log.info("Thread Excel démarré (CoInitialize fait).")


# Un "exécuteur" avec un seul thread : toutes les fonctions Excel passent par lui.
_thread_excel = ThreadPoolExecutor(
    max_workers=1,
    thread_name_prefix="excel",
    initializer=_demarrer_thread_excel,
)


# Heure de début de l'opération en cours dans le thread Excel (None si le thread est libre)
_debut_operation = None


def _appeler_puis_nettoyer(fonction, args, kwargs):
    """Appelle la fonction, puis libère les objets COM qui traînent."""
    global _debut_operation
    _debut_operation = time.time()
    try:
        return fonction(*args, **kwargs)
    finally:
        _debut_operation = None
        gc.collect()


def secondes_occupe():
    """Depuis combien de secondes le thread Excel est occupé (0 s'il est libre)."""
    debut = _debut_operation
    return 0 if debut is None else time.time() - debut


def envoyer_au_thread_excel(fonction, *args, **kwargs):
    """Envoie une fonction au thread Excel. Renvoie un 'Future' (résultat à venir)."""
    return _thread_excel.submit(_appeler_puis_nettoyer, fonction, args, kwargs)


# ---------------------------------------------------------------------------
# Erreurs COM -> message en français
# ---------------------------------------------------------------------------

def message_erreur_com(erreur):
    """Transforme une erreur COM en phrase lisible."""
    code = erreur.args[0] if erreur.args else None
    if code in (ERREUR_EXCEL_OCCUPE, ERREUR_EXCEL_OCCUPE_2):
        return ("Excel est occupé : une cellule est peut-être en cours de modification "
                "ou une boîte de dialogue est ouverte. Terminez-la puis réessayez.")
    # Le texte d'Excel se trouve souvent dans excepinfo[2]
    infos = erreur.args[2] if len(erreur.args) > 2 else None
    if infos and len(infos) > 2 and infos[2]:
        texte = str(infos[2]).strip()
    else:
        texte = str(erreur.args[1]) if len(erreur.args) > 1 else str(erreur)
    if "not trusted" in texte.lower() or "n'est pas fiable" in texte.lower():
        return MESSAGE_ACCES_VBA
    return f"Erreur Excel : {texte}"


# ---------------------------------------------------------------------------
# Connexion à Excel
# ---------------------------------------------------------------------------

def trouver_excel():
    """Renvoie l'Excel déjà ouvert, ou None s'il n'est pas trouvé.
    N'ouvre jamais Excel."""
    try:
        clsid = pywintypes.IID("Excel.Application")
        inconnu = pythoncom.GetActiveObject(clsid)
    except pythoncom.com_error:
        return None
    interface = inconnu.QueryInterface(pythoncom.IID_IDispatch)
    return dynamic.Dispatch(interface)


def numero_processus(excel):
    """Numéro du processus EXCEL.EXE (PID), trouvé grâce à sa fenêtre."""
    _, pid = win32process.GetWindowThreadProcessId(excel.Hwnd)
    return pid


def excel_est_64_bits(excel):
    """Regarde si le processus EXCEL.EXE est en 64 bits.
    Renvoie True, False, ou None si on ne peut pas savoir."""
    try:
        pid = numero_processus(excel)
        processus = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        try:
            # Sur un Windows 64 bits, un programme 32 bits tourne "sous WOW64".
            sous_wow64 = win32process.IsWow64Process(processus)
        finally:
            win32api.CloseHandle(processus)
        return not sous_wow64
    except Exception as erreur:
        log.warning("Impossible de savoir si Excel est en 64 bits : %s", erreur)
        return None


def acces_vba_autorise(excel):
    """Teste l'accès au modèle d'objet VBA. Renvoie True ou False."""
    try:
        nombre = excel.VBE.VBProjects.Count  # échoue si l'accès n'est pas approuvé
        return nombre >= 0
    except pythoncom.com_error:
        return False


def serveur_en_administrateur():
    """True si ce programme tourne en administrateur."""
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Outil : état d'Excel
# ---------------------------------------------------------------------------

def etat_excel():
    """Renvoie un texte qui décrit l'état d'Excel."""
    admin = "oui" if serveur_en_administrateur() else "non"
    excel = trouver_excel()
    if excel is None:
        return MESSAGE_EXCEL_INTROUVABLE + f"\n(Serveur en administrateur : {admin})"

    version = excel.Version
    build = int(excel.Build)  # Excel renvoie un nombre à virgule (20625.0)
    bits = excel_est_64_bits(excel)
    texte_bits = {True: "64 bits", False: "32 bits", None: "inconnu"}[bits]
    vba_ok = acces_vba_autorise(excel)
    nb_classeurs = excel.Workbooks.Count

    lignes = [
        "Excel trouvé.",
        f"Version : {version} (build {build})",
        f"Architecture : {texte_bits}",
        f"Classeurs ouverts : {nb_classeurs}",
        f"Accès au projet VBA : {'autorisé' if vba_ok else 'refusé'}",
        f"Serveur en administrateur : {admin}",
    ]
    if bits is False:
        lignes.append("Attention : Excel 32 bits. Ce serveur est prévu pour Excel 64 bits.")
    if not vba_ok:
        lignes.append("")
        lignes.append(MESSAGE_ACCES_VBA)
    return "\n".join(lignes)


# ---------------------------------------------------------------------------
# Petits outils communs
# ---------------------------------------------------------------------------

def obtenir_excel():
    """Renvoie l'Excel ouvert, ou refuse avec une explication."""
    excel = trouver_excel()
    if excel is None:
        raise Refus(MESSAGE_EXCEL_INTROUVABLE)
    return excel


def obtenir_ou_lancer_excel():
    """Renvoie l'Excel ouvert. S'il n'y en a pas, lance un Excel visible.
    Le serveur retient son numéro de processus pour le refermer plus tard,
    quand plus aucun classeur n'y sera ouvert (pas d'EXCEL.EXE fantôme)."""
    global PID_EXCEL_LANCE
    excel = trouver_excel()
    if excel is not None:
        return excel
    log.info("Aucun Excel trouvé : lancement d'un Excel visible.")
    excel = dynamic.Dispatch("Excel.Application")
    excel.Visible = True
    excel.UserControl = True  # Excel ne se ferme pas tout seul quand le serveur le lâche
    PID_EXCEL_LANCE = numero_processus(excel)
    return excel


def fermer_excel_si_vide(excel):
    """Referme Excel s'il a été lancé par le serveur et qu'il n'a plus aucun classeur.
    Renvoie un texte à ajouter au message, ou une chaîne vide."""
    global PID_EXCEL_LANCE
    if PID_EXCEL_LANCE is None or numero_processus(excel) != PID_EXCEL_LANCE:
        return ""  # c'est votre Excel : on n'y touche pas
    if excel.Workbooks.Count > 0:
        return ""
    excel.Quit()
    PID_EXCEL_LANCE = None
    log.info("Excel lancé par le serveur refermé (plus aucun classeur).")
    return "\nExcel, lancé par le serveur, a été refermé car plus aucun classeur n'y était ouvert."


def verifier_chemin(chemin):
    """Vérifie que le chemin est complet et dans un dossier autorisé.
    Renvoie le chemin nettoyé (objet Path), ou refuse."""
    if not chemin:
        raise Refus("Refusé : aucun chemin donné.")
    p = Path(chemin)
    if not p.is_absolute():
        raise Refus(f"Refusé : donnez le chemin complet (par exemple C:\\Dossier\\fichier.xlsm), pas « {chemin} ».")
    p = p.resolve()
    for dossier in DOSSIERS_AUTORISES:
        if p.is_relative_to(Path(dossier).resolve()):
            return p
    autorises = ", ".join(DOSSIERS_AUTORISES) or "aucun"
    raise Refus(f"Refusé : {p} n'est pas dans un dossier autorisé ({autorises}). "
                "Les dossiers autorisés se règlent dans config.json.")


def liste_classeurs(excel):
    """Renvoie la liste des classeurs ouverts (objets COM)."""
    return [excel.Workbooks.Item(i) for i in range(1, excel.Workbooks.Count + 1)]


def trouver_classeur(excel, nom):
    """Trouve un classeur ouvert par son nom (Classeur1.xlsm) ou son chemin complet."""
    nom_cherche = str(nom).strip().lower()
    for classeur in liste_classeurs(excel):
        if nom_cherche in (classeur.Name.lower(), classeur.FullName.lower()):
            return classeur
    noms = ", ".join(c.Name for c in liste_classeurs(excel)) or "aucun"
    raise Refus(f"Classeur « {nom} » introuvable. Classeurs ouverts : {noms}.")


def nom_format(classeur):
    """Description lisible du format du fichier."""
    if not classeur.Path:
        return "jamais enregistré"
    code = int(classeur.FileFormat)
    return NOMS_FORMATS.get(code, f"format Excel n°{code}")


def decrire_classeur(classeur):
    """Une ligne qui résume un classeur."""
    morceaux = [classeur.Name, nom_format(classeur)]
    morceaux.append("contient du code VBA" if classeur.HasVBProject else "pas de code VBA")
    if not classeur.Saved:
        morceaux.append("modifications non enregistrées")
    if classeur.ReadOnly:
        morceaux.append("lecture seule")
    if classeur.FullName.lower() in CLASSEURS_DU_SERVEUR:
        morceaux.append("ouvert par le serveur")
    try:
        if not classeur.Windows.Item(1).Visible:
            morceaux.append("caché")
    except pythoncom.com_error:
        pass
    texte = " | ".join(morceaux)
    if classeur.Path:
        texte += f"\n    {classeur.FullName}"
    return texte


def enregistrer_sans_boite_de_dialogue(excel, action):
    """Lance action() avec les alertes d'Excel coupées, puis les remet.
    Évite qu'une boîte de dialogue bloque Excel pendant un enregistrement."""
    alertes = excel.DisplayAlerts
    excel.DisplayAlerts = False
    try:
        action()
    finally:
        excel.DisplayAlerts = alertes


# ---------------------------------------------------------------------------
# Outils Excel
# ---------------------------------------------------------------------------

def lister_classeurs():
    excel = obtenir_excel()
    classeurs = liste_classeurs(excel)
    if not classeurs:
        return "Aucun classeur ouvert."
    lignes = [f"{len(classeurs)} classeur(s) ouvert(s) :"]
    for classeur in classeurs:
        lignes.append("- " + decrire_classeur(classeur))
    return "\n".join(lignes)


def ouvrir_classeur(chemin, lecture_seule=False):
    p = verifier_chemin(chemin)
    if not p.is_file():
        raise Refus(f"Fichier introuvable : {p}")
    excel = obtenir_ou_lancer_excel()

    for classeur in liste_classeurs(excel):
        if classeur.FullName.lower() == str(p).lower():
            return "Ce classeur est déjà ouvert : " + decrire_classeur(classeur)
        if classeur.Name.lower() == p.name.lower():
            raise Refus(f"Refusé : un autre classeur nommé « {classeur.Name} » est déjà ouvert "
                        f"({classeur.FullName}). Excel ne peut pas ouvrir deux classeurs de même nom.")

    # Les événements sont coupés pendant l'ouverture : Workbook_Open ne se lance pas.
    evenements = excel.EnableEvents
    excel.EnableEvents = False
    try:
        # Arguments : chemin, UpdateLinks=0 (ne pas mettre à jour les liaisons), lecture seule
        classeur = excel.Workbooks.Open(str(p), 0, bool(lecture_seule))
    finally:
        excel.EnableEvents = evenements

    CLASSEURS_DU_SERVEUR.add(classeur.FullName.lower())
    log.info("Classeur ouvert : %s", classeur.FullName)
    return ("Classeur ouvert : " + decrire_classeur(classeur) +
            "\n(La macro automatique Workbook_Open n'a pas été lancée.)")


def creer_classeur(chemin, confirm=False):
    p = verifier_chemin(chemin)
    if p.suffix.lower() != ".xlsm":
        raise Refus("Refusé : un nouveau classeur est toujours enregistré en .xlsm "
                    f"(classeur prenant en charge les macros). Exemple : {p.with_suffix('.xlsm')}")
    if not p.parent.is_dir():
        raise Refus(f"Refusé : le dossier {p.parent} n'existe pas.")
    if p.exists() and not confirm:
        raise Refus(f"Refusé : le fichier {p} existe déjà. "
                    "Pour l'écraser, relancez avec confirm=true.")

    excel = obtenir_ou_lancer_excel()
    for classeur in liste_classeurs(excel):
        if classeur.Name.lower() == p.name.lower():
            raise Refus(f"Refusé : un classeur nommé « {classeur.Name} » est déjà ouvert dans Excel.")

    classeur = excel.Workbooks.Add()
    try:
        enregistrer_sans_boite_de_dialogue(excel, lambda: classeur.SaveAs(str(p), 52))
    except Exception:
        classeur.Close(False)  # on ne laisse pas un classeur vide qui traîne
        raise

    CLASSEURS_DU_SERVEUR.add(classeur.FullName.lower())
    log.info("Classeur créé : %s", classeur.FullName)
    return "Classeur créé : " + decrire_classeur(classeur)


def enregistrer_classeur(nom):
    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom)
    if not classeur.Path:
        raise Refus(f"Refusé : « {classeur.Name} » n'a jamais été enregistré. "
                    "Utilisez excel_save_workbook_as avec un chemin en .xlsm.")
    verifier_chemin(classeur.FullName)
    if classeur.ReadOnly:
        raise Refus(f"Refusé : « {classeur.Name} » est ouvert en lecture seule.")
    if classeur.HasVBProject and int(classeur.FileFormat) in FORMATS_SANS_MACROS:
        raise Refus(f"Refusé : « {classeur.Name} » contient du code VBA mais son format "
                    f"({nom_format(classeur)}) ne garde pas les macros : le code serait perdu. "
                    "Utilisez excel_save_workbook_as avec un chemin en .xlsm.")

    enregistrer_sans_boite_de_dialogue(excel, classeur.Save)
    log.info("Classeur enregistré : %s", classeur.FullName)
    return f"Enregistré : {classeur.FullName}"


def enregistrer_classeur_sous(nom, chemin, confirm=False):
    p = verifier_chemin(chemin)
    extension = p.suffix.lower()
    if extension not in FORMATS:
        raise Refus(f"Refusé : extension « {extension} » non prise en charge. "
                    f"Extensions possibles : {', '.join(FORMATS)}.")
    code_format = FORMATS[extension]
    if not p.parent.is_dir():
        raise Refus(f"Refusé : le dossier {p.parent} n'existe pas.")

    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom)
    if classeur.HasVBProject and code_format in FORMATS_SANS_MACROS:
        raise Refus(f"Refusé : « {classeur.Name} » contient du code VBA. "
                    "Jamais de VBA en .xlsx (le code serait perdu) : choisissez .xlsm.")
    meme_fichier = classeur.FullName.lower() == str(p).lower()
    if p.exists() and not meme_fichier and not confirm:
        raise Refus(f"Refusé : le fichier {p} existe déjà. Pour l'écraser, relancez avec confirm=true.")
    for autre in liste_classeurs(excel):
        if autre.FullName != classeur.FullName and autre.Name.lower() == p.name.lower():
            raise Refus(f"Refusé : un autre classeur nommé « {autre.Name} » est ouvert dans Excel.")

    ancien = classeur.FullName.lower()
    enregistrer_sans_boite_de_dialogue(excel, lambda: classeur.SaveAs(str(p), code_format))

    # Le classeur a changé de nom : on met à jour la liste du serveur
    if ancien in CLASSEURS_DU_SERVEUR:
        CLASSEURS_DU_SERVEUR.discard(ancien)
        CLASSEURS_DU_SERVEUR.add(classeur.FullName.lower())
    log.info("Classeur enregistré sous : %s", classeur.FullName)
    return "Enregistré sous : " + decrire_classeur(classeur)


def fermer_classeur(nom, confirm=False):
    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom)
    cle = classeur.FullName.lower()
    if cle not in CLASSEURS_DU_SERVEUR:
        raise Refus(f"Refusé : « {classeur.Name} » n'a pas été ouvert par le serveur. "
                    "Je ne ferme pas un classeur que vous avez ouvert vous-même.")
    if not classeur.Saved and not confirm:
        raise Refus(f"Refusé : « {classeur.Name} » a des modifications non enregistrées. "
                    "Enregistrez-le d'abord (excel_save_workbook), "
                    "ou relancez avec confirm=true pour fermer SANS enregistrer.")

    nom_affiche = classeur.Name
    classeur.Close(False)  # False : ne pas enregistrer (déjà fait ou refusé par l'utilisateur)
    CLASSEURS_DU_SERVEUR.discard(cle)
    log.info("Classeur fermé : %s", nom_affiche)
    return f"Classeur fermé : {nom_affiche}" + fermer_excel_si_vide(excel)


# ---------------------------------------------------------------------------
# Outils : lire et écrire des cellules
# ---------------------------------------------------------------------------

MAX_LIGNES_LUES = 200          # au-delà, la lecture est coupée (réponse trop longue)
MAX_COLONNES_LUES = 30
MAX_CELLULES_ECRITES = 10000


def lettre_colonne(numero):
    """1 -> A, 2 -> B, ..., 27 -> AA."""
    lettres = ""
    while numero > 0:
        numero, reste = divmod(numero - 1, 26)
        lettres = chr(65 + reste) + lettres
    return lettres


def trouver_feuille(classeur, nom_feuille):
    """Trouve une feuille par son nom. Sans nom : la première feuille."""
    feuilles = [classeur.Worksheets.Item(i) for i in range(1, classeur.Worksheets.Count + 1)]
    if not nom_feuille:
        return feuilles[0]
    for feuille in feuilles:
        if feuille.Name.lower() == str(nom_feuille).strip().lower():
            return feuille
    noms = ", ".join(f.Name for f in feuilles)
    raise Refus(f"Feuille « {nom_feuille} » introuvable. Feuilles du classeur : {noms}.")


def obtenir_plage(feuille, plage):
    """Renvoie la plage demandée (ex. « A1:D10 »), ou refuse si elle n'existe pas."""
    try:
        return feuille.Range(plage)
    except pythoncom.com_error:
        raise Refus(f"Plage « {plage} » invalide (exemples : A1, A1:D10, B:B).")


def zone_depuis(feuille, ligne, colonne, nb_lignes, nb_colonnes):
    """Plage de nb_lignes × nb_colonnes qui commence à (ligne, colonne).
    On construit l'adresse (ex. « A1:B4 ») : Resize ne marche pas en mode dynamic."""
    adresse = (f"{lettre_colonne(colonne)}{ligne}:"
               f"{lettre_colonne(colonne + nb_colonnes - 1)}{ligne + nb_lignes - 1}")
    return feuille.Range(adresse)


def en_tableau(valeurs):
    """Excel renvoie une valeur seule pour une cellule, un tableau pour une plage.
    On renvoie toujours un tableau (liste de lignes)."""
    if isinstance(valeurs, tuple):
        return [list(ligne) for ligne in valeurs]
    return [[valeurs]]


# Une cellule en erreur arrive comme un nombre entier spécial : on le traduit
ERREURS_EXCEL = {
    -2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NOM?", -2146826288: "#NUL!",
    -2146826252: "#NOMBRE!", -2146826265: "#REF!", -2146826273: "#VALEUR!",
}


def texte_cellule(valeur):
    """Valeur d'une cellule en texte lisible (4.0 -> 4, 39.099999999999994 -> 39.1, vide -> rien)."""
    if valeur is None:
        return ""
    if isinstance(valeur, bool):
        return "VRAI" if valeur else "FAUX"
    if isinstance(valeur, int) and valeur in ERREURS_EXCEL:
        return ERREURS_EXCEL[valeur]
    if isinstance(valeur, float):
        return format(valeur, ".15g")  # 15 chiffres significatifs, comme Excel
    return str(valeur)


def lire_plage(nom_classeur, nom_feuille=None, plage=None, formules=False):
    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom_classeur)
    feuille = trouver_feuille(classeur, nom_feuille)
    noms_feuilles = ", ".join(classeur.Worksheets.Item(i).Name
                              for i in range(1, classeur.Worksheets.Count + 1))
    entete = f"Classeur « {classeur.Name} », feuilles : {noms_feuilles}.\n"

    if plage:
        zone = obtenir_plage(feuille, plage)
    else:
        if excel.WorksheetFunction.CountA(feuille.Cells) == 0:
            return entete + f"La feuille « {feuille.Name} » est vide."
        zone = feuille.UsedRange  # toute la zone remplie

    nb_lignes = zone.Rows.Count
    nb_colonnes = zone.Columns.Count
    coupe = nb_lignes > MAX_LIGNES_LUES or nb_colonnes > MAX_COLONNES_LUES
    if coupe:
        zone = zone_depuis(feuille, zone.Row, zone.Column,
                           min(nb_lignes, MAX_LIGNES_LUES), min(nb_colonnes, MAX_COLONNES_LUES))

    tableau = en_tableau(zone.Formula if formules else zone.Value)
    premiere_ligne = zone.Row
    premiere_colonne = zone.Column
    adresse = zone.Address.replace("$", "")

    quoi = "formules" if formules else "valeurs"
    lignes = [entete + f"Feuille « {feuille.Name} », plage {adresse} ({quoi}) :"]
    colonnes = [lettre_colonne(premiere_colonne + j) for j in range(len(tableau[0]))]
    largeur = len(str(premiere_ligne + len(tableau)))
    lignes.append(" " * largeur + " | " + " | ".join(colonnes))
    for i, ligne in enumerate(tableau):
        lignes.append(f"{premiere_ligne + i:>{largeur}} | " + " | ".join(texte_cellule(v) for v in ligne))
    if coupe:
        lignes.append(f"... (lecture coupée : {nb_lignes} lignes × {nb_colonnes} colonnes au total ; "
                      "demandez une plage plus petite)")
    return "\n".join(lignes)


def ecrire_plage(nom_classeur, nom_feuille, cellule_depart, valeurs, confirm=False):
    # Le tableau de valeurs : une liste de lignes, chaque ligne une liste de valeurs
    if not valeurs or not isinstance(valeurs, list) or not all(isinstance(l, list) for l in valeurs):
        raise Refus("Refusé : valeurs attendues sous forme de tableau, par exemple [[\"Nom\", \"Âge\"], [\"Paul\", 30]].")
    nb_colonnes = max(len(ligne) for ligne in valeurs)
    if nb_colonnes == 0:
        raise Refus("Refusé : aucune valeur à écrire.")
    if len(valeurs) * nb_colonnes > MAX_CELLULES_ECRITES:
        raise Refus(f"Refusé : {MAX_CELLULES_ECRITES} cellules au maximum en une fois.")
    # Lignes de longueurs différentes : on complète avec des cellules vides
    tableau = [list(ligne) + [None] * (nb_colonnes - len(ligne)) for ligne in valeurs]

    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom_classeur)
    if not classeur.Path:
        raise Refus(f"Refusé : « {classeur.Name} » n'a jamais été enregistré "
                    "(il doit se trouver dans un dossier autorisé).")
    verifier_chemin(classeur.FullName)
    if classeur.ReadOnly:
        raise Refus(f"Refusé : « {classeur.Name} » est ouvert en lecture seule.")
    feuille = trouver_feuille(classeur, nom_feuille)
    depart = obtenir_plage(feuille, cellule_depart)
    zone = zone_depuis(feuille, depart.Row, depart.Column, len(tableau), nb_colonnes)
    adresse = zone.Address.replace("$", "")

    # Ne pas écraser des cellules remplies sans accord
    deja_remplies = int(excel.WorksheetFunction.CountA(zone))
    if deja_remplies > 0 and not confirm:
        raise Refus(f"Refusé : {deja_remplies} cellule(s) de {feuille.Name}!{adresse} contiennent déjà "
                    "des données. Pour les remplacer, relancez avec confirm=true.")

    sauvegarde = faire_sauvegarde(classeur)
    zone.Value = tuple(tuple(ligne) for ligne in tableau)
    log.info("Écriture de %s!%s dans %s", feuille.Name, adresse, classeur.Name)
    return (f"{len(tableau) * nb_colonnes} cellule(s) écrite(s) dans {feuille.Name}!{adresse}.\n"
            f"Sauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}")


# ---------------------------------------------------------------------------
# Accès au projet VBA
# ---------------------------------------------------------------------------

def obtenir_projet(nom_classeur):
    """Renvoie (excel, classeur, projet VBA) après les vérifications :
    accès VBA autorisé, projet non protégé."""
    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom_classeur)
    try:
        projet = classeur.VBProject
        projet.VBComponents.Count  # échoue si l'accès n'est pas approuvé
    except pythoncom.com_error:
        raise Refus(MESSAGE_ACCES_VBA)
    if projet.Protection == 1:  # 1 = vbext_pp_locked
        raise Refus(f"Le projet VBA de « {classeur.Name} » est protégé par un mot de passe. "
                    "Je ne contourne pas cette protection : déverrouillez-le vous-même dans l'éditeur VBA.")
    return excel, classeur, projet


def liste_modules(projet):
    """Renvoie la liste des modules (objets COM VBComponent)."""
    composants = projet.VBComponents
    return [composants.Item(i) for i in range(1, composants.Count + 1)]


def trouver_module(projet, nom_module):
    """Trouve un module par son nom (sans tenir compte des majuscules)."""
    for module in liste_modules(projet):
        if module.Name.lower() == str(nom_module).strip().lower():
            return module
    noms = ", ".join(m.Name for m in liste_modules(projet))
    raise Refus(f"Module « {nom_module} » introuvable. Modules du projet : {noms}.")


def type_module(module):
    """Description lisible du type de module."""
    return TYPES_MODULES.get(int(module.Type), (f"type n°{module.Type}", ".txt"))[0]


def lignes_du_module(module):
    """Renvoie le code du module sous forme de liste de lignes."""
    code_module = module.CodeModule
    nombre = code_module.CountOfLines
    if nombre == 0:
        return []
    return code_module.Lines(1, nombre).split("\r\n")


def trouver_procedures(lignes):
    """Repère les Sub, Function et Property dans une liste de lignes.
    Renvoie une liste de dictionnaires (numéros de ligne comptés à partir de 1)."""
    procedures = []
    en_cours = None
    i = 0
    while i < len(lignes):
        ligne = lignes[i]
        if en_cours is None:
            trouve = MOTIF_DEBUT_PROCEDURE.match(ligne)
            if trouve:
                debut = i + 1  # numéro de la première ligne de la déclaration
                # La déclaration peut continuer sur plusieurs lignes (« _ » en fin de ligne)
                declaration = ligne.strip()
                while declaration.endswith(" _") and i + 1 < len(lignes):
                    i += 1
                    declaration = declaration[:-1] + lignes[i].strip()
                en_cours = {
                    "nom": trouve.group(3),
                    "genre": " ".join(trouve.group(2).split()),  # "Property  Get" -> "Property Get"
                    "portee": trouve.group(1) or "Public (par défaut)",
                    "debut": debut,
                    "declaration": declaration,
                }
        elif MOTIF_FIN_PROCEDURE.match(ligne):
            en_cours["fin"] = i + 1
            procedures.append(en_cours)
            en_cours = None
        i += 1
    return procedures


def numeroter(lignes, premier_numero=1):
    """Ajoute les numéros de ligne devant chaque ligne de code."""
    largeur = len(str(premier_numero + len(lignes)))
    return "\n".join(f"{n:>{largeur}} | {texte}"
                     for n, texte in enumerate(lignes, start=premier_numero))


# ---------------------------------------------------------------------------
# Outils VBA en lecture
# ---------------------------------------------------------------------------

def lister_modules(nom_classeur):
    _, classeur, projet = obtenir_projet(nom_classeur)
    lignes = [f"Modules VBA de « {classeur.Name} » :"]
    for module in liste_modules(projet):
        nombre = module.CodeModule.CountOfLines
        lignes.append(f"- {module.Name} | {type_module(module)} | {nombre} ligne(s)")
    return "\n".join(lignes)


def lire_module(nom_classeur, nom_module, ligne_debut=None, ligne_fin=None):
    _, classeur, projet = obtenir_projet(nom_classeur)
    module = trouver_module(projet, nom_module)
    lignes = lignes_du_module(module)
    entete = f"Module {module.Name} ({type_module(module)}) de « {classeur.Name} », {len(lignes)} ligne(s)"
    if not lignes:
        return entete + " : module vide."

    debut = max(1, ligne_debut or 1)
    fin = min(len(lignes), ligne_fin or len(lignes))
    if debut > fin:
        raise Refus(f"Lignes demandées hors du module (il a {len(lignes)} lignes).")
    if (debut, fin) != (1, len(lignes)):
        entete += f" — lignes {debut} à {fin}"
    return entete + " :\n" + numeroter(lignes[debut - 1:fin], debut)


def lister_procedures(nom_classeur, nom_module):
    _, classeur, projet = obtenir_projet(nom_classeur)
    module = trouver_module(projet, nom_module)
    procedures = trouver_procedures(lignes_du_module(module))
    if not procedures:
        return f"Aucune procédure (Sub, Function, Property) dans le module {module.Name}."
    lignes = [f"Procédures du module {module.Name} :"]
    for p in procedures:
        lignes.append(f"- {p['nom']} | {p['genre']} | {p['portee']} | "
                      f"lignes {p['debut']} à {p['fin']}\n    {p['declaration']}")
    return "\n".join(lignes)


def procedure_de_la_ligne(procedures, numero):
    """Nom de la procédure qui contient la ligne, ou 'déclarations' (haut du module)."""
    for p in procedures:
        if p["debut"] <= numero <= p["fin"]:
            return p["nom"]
    return "déclarations"


def chercher_code(nom_classeur, texte, respecter_casse=False):
    if not texte:
        raise Refus("Refusé : texte à chercher vide.")
    _, classeur, projet = obtenir_projet(nom_classeur)
    cherche = texte if respecter_casse else texte.lower()
    resultats = []
    for module in liste_modules(projet):
        lignes = lignes_du_module(module)
        procedures = trouver_procedures(lignes)
        for numero, ligne in enumerate(lignes, start=1):
            compare = ligne if respecter_casse else ligne.lower()
            if cherche in compare:
                procedure = procedure_de_la_ligne(procedures, numero)
                resultats.append(f"- {module.Name}, ligne {numero} ({procedure}) : {ligne.strip()}")

    if not resultats:
        return f"« {texte} » introuvable dans le projet VBA de « {classeur.Name} »."
    limite = 200
    texte_resultat = f"{len(resultats)} résultat(s) pour « {texte} » :\n" + "\n".join(resultats[:limite])
    if len(resultats) > limite:
        texte_resultat += f"\n... ({len(resultats) - limite} autres résultats non affichés)"
    return texte_resultat


def exporter_modules(nom_classeur, dossier, modules=None, confirm=False):
    dossier = verifier_chemin(dossier)
    _, classeur, projet = obtenir_projet(nom_classeur)

    # Modules à exporter : ceux demandés, sinon tous ceux qui contiennent du code
    if modules:
        a_exporter = [trouver_module(projet, nom) for nom in modules]
    else:
        a_exporter = [m for m in liste_modules(projet)
                      if int(m.Type) != 100 or m.CodeModule.CountOfLines > 0]
    if not a_exporter:
        return "Aucun module à exporter (le projet ne contient pas de code)."

    # Chemin de chaque fichier, et vérification qu'on n'écrase rien sans accord
    fichiers = []
    for module in a_exporter:
        extension = TYPES_MODULES.get(int(module.Type), ("", ".txt"))[1]
        fichiers.append((module, dossier / (module.Name + extension)))
    existants = [str(f) for _, f in fichiers if f.exists()]
    if existants and not confirm:
        raise Refus("Refusé : ces fichiers existent déjà : " + ", ".join(existants) +
                    ". Pour les écraser, relancez avec confirm=true.")

    dossier.mkdir(parents=True, exist_ok=True)
    lignes = [f"{len(fichiers)} module(s) exporté(s) dans {dossier} :"]
    for module, fichier in fichiers:
        module.Export(str(fichier))
        if fichier.suffix == ".frm":
            lignes.append(f"- {fichier.name} (+ {fichier.stem}.frx : le dessin du formulaire)")
        else:
            lignes.append(f"- {fichier.name}")
    log.info("Export de %d modules de %s vers %s", len(fichiers), classeur.Name, dossier)
    return "\n".join(lignes)


# ---------------------------------------------------------------------------
# Outils VBA en écriture
# ---------------------------------------------------------------------------

# Nom de module VBA valide : une lettre, puis lettres, chiffres ou _ (31 caractères maximum)
MOTIF_NOM_MODULE = re.compile(r"[A-Za-z][A-Za-z0-9_]{0,30}")

# Dans un fichier .bas / .cls / .frm exporté : Attribute VB_Name = "NomDuModule"
MOTIF_VB_NAME = re.compile(r'^Attribute VB_Name = "([^"]+)"', re.MULTILINE)

RAPPEL_ENREGISTRER = ("Le classeur n'est PAS enregistré : utilisez excel_save_workbook "
                      "quand le résultat vous convient.")


def preparer_modification(nom_classeur):
    """À appeler avant toute modification du VBA.
    Vérifie que la modification est permise, puis fait la copie de sauvegarde.
    Renvoie (classeur, projet, chemin de la sauvegarde)."""
    _, classeur, projet = obtenir_projet(nom_classeur)
    if not classeur.Path:
        raise Refus(f"Refusé : « {classeur.Name} » n'a jamais été enregistré, "
                    "donc aucune sauvegarde n'est possible. Enregistrez-le d'abord en .xlsm "
                    "(excel_save_workbook_as).")
    verifier_chemin(classeur.FullName)
    if int(classeur.FileFormat) in FORMATS_SANS_MACROS:
        raise Refus(f"Refusé : « {classeur.Name} » est au format {nom_format(classeur)} : "
                    "le code VBA serait perdu. Enregistrez-le d'abord en .xlsm "
                    "(excel_save_workbook_as).")
    sauvegarde = faire_sauvegarde(classeur)
    return classeur, projet, sauvegarde


def faire_sauvegarde(classeur):
    """Copie le classeur (tel qu'il est en mémoire) dans _sauvegardes, à côté du fichier.
    Le classeur lui-même n'est pas enregistré."""
    dossier = Path(classeur.Path) / "_sauvegardes"
    dossier.mkdir(exist_ok=True)
    nom = Path(classeur.Name)
    horodatage = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]  # jusqu'aux millisecondes
    chemin = dossier / f"{nom.stem}_{horodatage}{nom.suffix}"
    classeur.SaveCopyAs(str(chemin))
    log.info("Sauvegarde : %s", chemin)
    supprimer_vieilles_sauvegardes(dossier, nom)
    return chemin


def supprimer_vieilles_sauvegardes(dossier, nom):
    """Ne garde que les SAUVEGARDES_A_GARDER dernières sauvegardes de ce classeur.
    Seuls les fichiers nommés exactement Nom_AAAAMMJJ_HHMMSS_mmm.ext sont concernés."""
    motif = re.compile(re.escape(nom.stem) + r"_\d{8}_\d{6}_\d{3}" + re.escape(nom.suffix), re.IGNORECASE)
    sauvegardes = sorted(f for f in dossier.iterdir() if motif.fullmatch(f.name))
    # Les noms contiennent la date : l'ordre alphabétique est aussi l'ordre chronologique
    a_supprimer = sauvegardes[:-SAUVEGARDES_A_GARDER] if SAUVEGARDES_A_GARDER > 0 else []
    for vieux in a_supprimer:
        vieux.unlink()
        log.info("Ancienne sauvegarde supprimée : %s", vieux)


def preparer_code(code):
    """Met les fins de ligne au format de VBA (\\r\\n) et retire les lignes vides de la fin."""
    lignes = str(code).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lignes and not lignes[-1].strip():
        lignes.pop()
    return "\r\n".join(lignes)


def chercher_procedure(module, nom, genre):
    """Renvoie la procédure du module qui a ce nom et ce genre (Sub, Function...), ou None."""
    for p in trouver_procedures(lignes_du_module(module)):
        if p["nom"].lower() == nom.lower() and p["genre"].lower() == genre.lower():
            return p
    return None


def creer_module(nom_classeur, nom_module, genre="standard", code=""):
    genres = {"standard": 1, "classe": 2, "class": 2}
    if genre.lower() not in genres:
        raise Refus("Refusé : genre « standard » ou « classe » attendu.")
    if not MOTIF_NOM_MODULE.fullmatch(nom_module or ""):
        raise Refus(f"Refusé : « {nom_module} » n'est pas un nom de module valide "
                    "(une lettre, puis lettres sans accent, chiffres ou _, 31 caractères au plus).")

    _, _, projet = obtenir_projet(nom_classeur)
    for module in liste_modules(projet):
        if module.Name.lower() == nom_module.lower():
            raise Refus(f"Refusé : un module « {module.Name} » existe déjà.")

    classeur, projet, sauvegarde = preparer_modification(nom_classeur)
    module = projet.VBComponents.Add(genres[genre.lower()])
    module.Name = nom_module
    if code.strip():
        module.CodeModule.AddFromString(preparer_code(code))
    nombre = module.CodeModule.CountOfLines
    log.info("Module créé : %s dans %s", nom_module, classeur.Name)
    return (f"Module {module.Name} créé ({type_module(module)}, {nombre} ligne(s)).\n"
            f"Sauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}" + avertissements_64bits(code))


def ecrire_module(nom_classeur, nom_module, code, confirm=False):
    if not confirm:
        raise Refus("Refusé : remplacer tout le code d'un module demande confirm=true. "
                    "Pour changer une seule procédure, utilisez vba_write_procedure.")
    _, _, projet = obtenir_projet(nom_classeur)
    trouver_module(projet, nom_module)  # refuse tout de suite si le module n'existe pas

    classeur, projet, sauvegarde = preparer_modification(nom_classeur)
    code_module = trouver_module(projet, nom_module).CodeModule
    ancien = code_module.CountOfLines
    if ancien > 0:
        code_module.DeleteLines(1, ancien)
    if str(code).strip():
        code_module.AddFromString(preparer_code(code))
    log.info("Module remplacé : %s dans %s", nom_module, classeur.Name)
    return (f"Code du module {nom_module} remplacé : {ancien} ligne(s) avant, "
            f"{code_module.CountOfLines} ligne(s) maintenant.\n"
            f"Sauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}" + avertissements_64bits(code))


def ecrire_procedure(nom_classeur, nom_module, code):
    # Le code doit contenir exactement une procédure complète (Sub ... End Sub, etc.)
    nouvelles_lignes = preparer_code(code).split("\r\n")
    trouvees = trouver_procedures(nouvelles_lignes)
    if len(trouvees) != 1:
        raise Refus("Refusé : le code doit contenir exactement une procédure complète "
                    f"(de « Sub ... » à « End Sub », par exemple). Trouvé : {len(trouvees)}.")
    nouvelle = trouvees[0]

    _, _, projet = obtenir_projet(nom_classeur)
    trouver_module(projet, nom_module)  # refuse tout de suite si le module n'existe pas

    classeur, projet, sauvegarde = preparer_modification(nom_classeur)
    module = trouver_module(projet, nom_module)
    code_module = module.CodeModule
    texte = "\r\n".join(nouvelles_lignes)

    # Procédure de même nom et de même genre déjà présente ? On la remplace. Sinon on ajoute.
    existante = chercher_procedure(module, nouvelle["nom"], nouvelle["genre"])
    if existante:
        code_module.DeleteLines(existante["debut"], existante["fin"] - existante["debut"] + 1)
        code_module.InsertLines(existante["debut"], texte)
        action = f"remplacée (anciennes lignes {existante['debut']} à {existante['fin']})"
    else:
        fin = code_module.CountOfLines
        if fin > 0 and code_module.Lines(fin, 1).strip():
            texte = "\r\n" + texte  # une ligne vide pour séparer de ce qui précède
        code_module.InsertLines(fin + 1, texte)
        action = "ajoutée à la fin du module"

    # Vérification : on relit le module pour donner la position finale
    apres = chercher_procedure(module, nouvelle["nom"], nouvelle["genre"])
    position = f"lignes {apres['debut']} à {apres['fin']}" if apres else "introuvable après écriture !"
    log.info("Procédure %s %s dans %s.%s", nouvelle["nom"], action, classeur.Name, nom_module)
    return (f"{nouvelle['genre']} {nouvelle['nom']} {action}. Position : {position}.\n"
            f"Sauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}" + avertissements_64bits(code))


def supprimer_module(nom_classeur, nom_module, confirm=False):
    if not confirm:
        raise Refus("Refusé : supprimer un module demande confirm=true.")
    _, _, projet = obtenir_projet(nom_classeur)
    module = trouver_module(projet, nom_module)
    if int(module.Type) == 100:
        raise Refus(f"Refusé : {module.Name} est le module d'une feuille ou de ThisWorkbook : "
                    "il ne peut pas être supprimé. Pour vider son code : vba_write_module avec un code vide.")

    classeur, projet, sauvegarde = preparer_modification(nom_classeur)
    module = trouver_module(projet, nom_module)
    nom_affiche = module.Name
    projet.VBComponents.Remove(module)
    log.info("Module supprimé : %s dans %s", nom_affiche, classeur.Name)
    return f"Module {nom_affiche} supprimé.\nSauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}"


def importer_module(nom_classeur, chemin_fichier, confirm=False):
    fichier = verifier_chemin(chemin_fichier)
    if fichier.suffix.lower() not in (".bas", ".cls", ".frm"):
        raise Refus("Refusé : seuls les fichiers .bas, .cls et .frm peuvent être importés.")
    if not fichier.is_file():
        raise Refus(f"Fichier introuvable : {fichier}")

    # Nom du module écrit dans le fichier (les fichiers VBA sont en Windows-1252)
    contenu = fichier.read_text(encoding="cp1252", errors="replace")
    trouve = MOTIF_VB_NAME.search(contenu)
    nom_module = trouve.group(1) if trouve else None

    # Un module du même nom existe-t-il déjà ?
    _, _, projet = obtenir_projet(nom_classeur)
    existant = None
    if nom_module:
        for module in liste_modules(projet):
            if module.Name.lower() == nom_module.lower():
                existant = module
    if existant is not None:
        if int(existant.Type) == 100:
            raise Refus(f"Refusé : {existant.Name} est le module d'une feuille ou de ThisWorkbook : "
                        "l'import créerait un doublon. Utilisez vba_write_module pour changer son code.")
        if not confirm:
            raise Refus(f"Refusé : le module {existant.Name} existe déjà. "
                        "Pour le remplacer par le fichier, relancez avec confirm=true.")

    classeur, projet, sauvegarde = preparer_modification(nom_classeur)
    remplace = ""
    if existant is not None:
        projet.VBComponents.Remove(trouver_module(projet, nom_module))
        remplace = " (l'ancien module a été remplacé)"
    existant = None  # on lâche l'objet COM de l'ancien module
    nouveau = projet.VBComponents.Import(str(fichier))
    nom_final = nouveau.Name
    texte = (f"Module {nom_final} importé depuis {fichier.name}{remplace} : "
             f"{type_module(nouveau)}, {nouveau.CodeModule.CountOfLines} ligne(s).")
    if nom_module and nom_final.lower() != nom_module.lower():
        texte += (f"\nAttention : Excel l'a nommé {nom_final} au lieu de {nom_module} "
                  "(un module de ce nom existait encore).")
    log.info("Import de %s dans %s -> %s", fichier, classeur.Name, nom_final)
    return f"{texte}\nSauvegarde : {sauvegarde}\n{RAPPEL_ENREGISTRER}"


# ---------------------------------------------------------------------------
# Boîtes de dialogue d'Excel (erreur de compilation, erreur d'exécution)
# ---------------------------------------------------------------------------

def boites_de_dialogue(pid):
    """Liste des boîtes de dialogue visibles (classe Windows « #32770 ») du processus Excel."""
    trouvees = []

    def examiner(fenetre, _):
        if (win32gui.GetClassName(fenetre) == "#32770" and win32gui.IsWindowVisible(fenetre)
                and win32process.GetWindowThreadProcessId(fenetre)[1] == pid):
            trouvees.append(fenetre)
        return True

    win32gui.EnumWindows(examiner, None)
    return trouvees


def contenu_boite(fenetre):
    """Renvoie (titre, message, boutons) d'une boîte de dialogue.
    boutons : dictionnaire texte du bouton -> fenêtre du bouton."""
    textes = []
    boutons = {}

    def examiner(enfant, _):
        classe = win32gui.GetClassName(enfant)
        texte = win32gui.GetWindowText(enfant)
        if classe == "Static" and texte:
            textes.append(texte)
        elif classe == "Button" and texte:
            boutons[texte.replace("&", "")] = enfant
        return True

    win32gui.EnumChildWindows(fenetre, examiner, None)
    message = " ".join(" ".join(t.split()) for t in textes)  # espaces et retours à la ligne simplifiés
    return win32gui.GetWindowText(fenetre), message, boutons


# ---------------------------------------------------------------------------
# Outil : compilation
# ---------------------------------------------------------------------------

ID_COMMANDE_COMPILER = 578   # « Compiler VBAProject » dans le menu Débogage de l'éditeur VBA
DELAI_COMPILATION = 30       # secondes


def emplacement_erreur(vbe):
    """Après une erreur de compilation, l'éditeur VBA sélectionne le code fautif.
    Renvoie un texte « module X, ligne N : code », ou une chaîne vide."""
    try:
        panneau = vbe.ActiveCodePane
        code_module = panneau.CodeModule
        ligne_debut, _, _, _ = panneau.GetSelection()
        code = code_module.Lines(ligne_debut, 1).strip()
        return f"module {code_module.Parent.Name}, ligne {ligne_debut} : {code}"
    except Exception as erreur:
        log.warning("Emplacement de l'erreur illisible : %s", erreur)
        return ""


def compiler_projet(nom_classeur):
    excel, classeur, projet = obtenir_projet(nom_classeur)
    pid = numero_processus(excel)
    vbe = excel.VBE
    editeur_visible_avant = vbe.MainWindow.Visible
    try:
        vbe.ActiveVBProject = projet  # la commande compile le projet actif
        bouton = vbe.CommandBars.FindControl(1, ID_COMMANDE_COMPILER)
        if bouton is None:
            return "Compilation non vérifiable : la commande « Compiler » est introuvable dans l'éditeur VBA."
        if not bouton.Enabled:
            # Le bouton est grisé quand le projet est déjà compilé et n'a pas changé depuis
            return (f"Compilation réussie : le projet de « {classeur.Name} » était déjà compilé "
                    "et n'a pas été modifié depuis.")

        deja_ouvertes = set(boites_de_dialogue(pid))
        bouton.Execute()

        # La boîte d'erreur apparaît APRÈS Execute : on surveille pendant un moment
        limite = time.time() + DELAI_COMPILATION
        while time.time() < limite:
            nouvelles = [b for b in boites_de_dialogue(pid) if b not in deja_ouvertes]
            if nouvelles:
                titre, message, _ = contenu_boite(nouvelles[0])
                win32gui.PostMessage(nouvelles[0], win32con.WM_CLOSE, 0, 0)  # comme cliquer sur OK
                time.sleep(0.3)
                lieu = emplacement_erreur(vbe)
                texte = f"ÉCHEC de la compilation de « {classeur.Name} ».\nMessage : {message or titre}"
                if lieu:
                    texte += f"\nEmplacement : {lieu}"
                log.info("Compilation en échec : %s | %s", message, lieu)
                return texte
            if not bouton.Enabled:
                log.info("Compilation réussie : %s", classeur.Name)
                return f"Compilation réussie : le projet de « {classeur.Name} » ne contient pas d'erreur de compilation."
            time.sleep(0.2)
        return (f"Compilation non vérifiable : ni réussite ni message d'erreur constatés "
                f"en {DELAI_COMPILATION} secondes.")
    finally:
        # L'éditeur VBA s'ouvre tout seul en cas d'erreur : on le remet comme avant
        if not editeur_visible_avant:
            vbe.MainWindow.Visible = False


# ---------------------------------------------------------------------------
# Outil : lancer une macro
# ---------------------------------------------------------------------------

# Nom de macro accepté : « Macro » ou « Module.Macro »
MOTIF_NOM_MACRO = re.compile(r"[A-Za-z]\w*(\.[A-Za-z]\w*)?")


def surveiller_erreurs_execution(pid, arret, infos):
    """Tourne dans un thread à part pendant qu'une macro s'exécute.
    Si la boîte « Erreur d'exécution » de VBA apparaît, lit son message et clique sur « Fin ».
    Les MsgBox de la macro elle-même ne sont pas touchées."""
    while not arret.is_set():
        for boite in boites_de_dialogue(pid):
            titre, message, boutons = contenu_boite(boite)
            # La boîte d'erreur d'exécution a un bouton « Débogage » (« Debug » en anglais)
            if any(nom in boutons for nom in ("Débogage", "Debug")):
                infos["erreur"] = message or titre
                bouton_fin = boutons.get("Fin") or boutons.get("End")
                if bouton_fin:
                    win32gui.PostMessage(bouton_fin, win32con.BM_CLICK, 0, 0)
                else:
                    win32gui.PostMessage(boite, win32con.WM_CLOSE, 0, 0)
                time.sleep(0.5)
        time.sleep(0.2)


def lancer_macro(nom_classeur, macro, arguments=None):
    excel = obtenir_excel()
    classeur = trouver_classeur(excel, nom_classeur)
    if not classeur.Path:
        raise Refus(f"Refusé : « {classeur.Name} » n'a jamais été enregistré "
                    "(il doit se trouver dans un dossier autorisé).")
    verifier_chemin(classeur.FullName)
    if not MOTIF_NOM_MACRO.fullmatch(macro or ""):
        raise Refus(f"Refusé : « {macro} » n'est pas un nom de macro valide (« Macro » ou « Module.Macro »).")
    arguments = list(arguments or [])
    if len(arguments) > 30:
        raise Refus("Refusé : 30 arguments au maximum.")

    # Nom complet attendu par Excel : 'Classeur.xlsm'!Module.Macro
    nom_complet = "'" + classeur.Name.replace("'", "''") + "'!" + macro
    pid = numero_processus(excel)
    arret = threading.Event()
    infos = {}
    surveillant = threading.Thread(target=surveiller_erreurs_execution,
                                   args=(pid, arret, infos), daemon=True)
    surveillant.start()
    log.info("Lancement de la macro %s %s", nom_complet, arguments)
    try:
        resultat = excel.Run(nom_complet, *arguments)
    except pythoncom.com_error as erreur:
        if "erreur" in infos:
            return f"La macro {macro} s'est arrêtée sur une erreur d'exécution : {infos['erreur']}"
        raise Refus(f"La macro {macro} n'a pas pu être lancée ou s'est arrêtée : "
                    f"{message_erreur_com(erreur)}")
    finally:
        arret.set()

    if "erreur" in infos:
        return f"La macro {macro} s'est arrêtée sur une erreur d'exécution : {infos['erreur']}"
    texte = f"Macro {macro} terminée."
    if resultat is not None:
        texte += f"\nValeur renvoyée : {resultat}"
    return texte


# ---------------------------------------------------------------------------
# Outil : vérification 64 bits
# ---------------------------------------------------------------------------

# Declare [PtrSafe] Sub|Function Nom
MOTIF_DECLARE = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Declare\s+(PtrSafe\s+)?(?:Sub|Function)\s+(\w+)",
                           re.IGNORECASE)
# Paramètre qui ressemble à un pointeur ou un handle (hWnd, hDC, lpBuffer, pData...) déclaré As Long
MOTIF_POINTEUR_LONG = re.compile(r"\b(h[A-Z]\w*|hwnd\w*|lp[A-Z]\w*|p[A-Z]\w*|\w*[Hh]andle\w*)\s+As\s+Long\b")
# Fonctions de Windows qui renvoient un handle ou un pointeur (à déclarer As LongPtr)
FONCTIONS_POINTEUR = {
    "findwindow", "findwindowex", "getdc", "getwindowdc", "getforegroundwindow", "getactivewindow",
    "getdesktopwindow", "getparent", "setparent", "loadlibrary", "getmodulehandle", "getprocaddress",
    "sendmessage", "callwindowproc", "createwindowex", "globalalloc", "globallock", "openprocess",
    "shellexecute", "getwindowlongptr", "setwindowlongptr",
}
# Contrôles MSCOMCTL (TreeView, ListView, DTPicker...) : absents d'Office 64 bits
REFERENCES_MSCOMCTL = ("mscomctllib", "mscomctl2")


def verifier_lignes_64bits(lignes):
    """Cherche le code non compatible 64 bits dans une liste de lignes.
    Renvoie une liste de (numéro de ligne, explication)."""
    problemes = []
    # Pour #If ... #Else ... #End If : True dans la partie « ancien Office »,
    # False dans la partie « Office moderne », None pour un #If sans rapport (#If Mac...).
    pile_si = []
    i = 0
    while i < len(lignes):
        numero = i + 1
        instruction = lignes[i]
        # Une instruction peut continuer sur plusieurs lignes (« _ » en fin de ligne)
        while instruction.rstrip().endswith(" _") and i + 1 < len(lignes):
            i += 1
            instruction = instruction.rstrip()[:-1] + " " + lignes[i].strip()
        i += 1
        texte = instruction.strip()
        bas = texte.lower()

        # Compilation conditionnelle : #If VBA7 / #If Win64 ... #Else (ancien Office) ... #End If
        if bas.startswith("#if "):
            moderne = ("vba7" in bas or "win64" in bas)
            negation = " not " in f" {bas} "
            pile_si.append(negation if moderne else None)
            continue
        if bas.startswith("#elseif"):
            continue
        if bas.startswith("#else") and pile_si:
            if pile_si[-1] is not None:
                pile_si[-1] = not pile_si[-1]
            continue
        if bas.startswith("#end if") and pile_si:
            pile_si.pop()
            continue
        if any(etat is True for etat in pile_si):
            continue  # code réservé à l'ancien Office 32 bits : pas concerné

        if texte.startswith("'") or bas.startswith("rem "):
            continue
        declare = MOTIF_DECLARE.match(instruction)
        if declare:
            nom = declare.group(2)
            if not declare.group(1):
                problemes.append((numero, f"Declare {nom} sans PtrSafe : ne compile pas en 64 bits. "
                                          "Ajouter PtrSafe (et LongPtr pour les handles et pointeurs)."))
            for parametre in MOTIF_POINTEUR_LONG.findall(instruction):
                problemes.append((numero, f"{nom} : « {parametre} As Long » ressemble à un handle ou un "
                                          "pointeur : utiliser LongPtr."))
            nom_api = re.sub(r"[AW]$", "", nom).lower()
            if nom_api in FONCTIONS_POINTEUR and re.search(r"\)\s*As\s+Long\s*$", instruction):
                problemes.append((numero, f"{nom} renvoie un handle ou un pointeur : déclarer le "
                                          "résultat As LongPtr au lieu de As Long."))
            if nom_api in ("getwindowlong", "setwindowlong"):
                problemes.append((numero, f"{nom} : en 64 bits, utiliser GetWindowLongPtr / SetWindowLongPtr."))
        if "mscomctllib." in bas or "mscomctl2." in bas:
            problemes.append((numero, "Contrôle MSCOMCTL (TreeView, ListView, DTPicker...) : "
                                      "indisponible dans Office 64 bits."))
    return problemes


def avertissements_64bits(code):
    """Texte d'avertissement à ajouter après l'écriture de code, ou chaîne vide."""
    problemes = verifier_lignes_64bits(preparer_code(code).split("\r\n"))
    if not problemes:
        return ""
    lignes = ["Attention, code non compatible 64 bits :"]
    lignes += [f"- ligne {n} du code fourni : {explication}" for n, explication in problemes]
    return "\n" + "\n".join(lignes)


def verifier_64bits(nom_classeur):
    _, classeur, projet = obtenir_projet(nom_classeur)
    resultats = []
    for module in liste_modules(projet):
        for numero, explication in verifier_lignes_64bits(lignes_du_module(module)):
            resultats.append(f"- {module.Name}, ligne {numero} : {explication}")

    # Références aux contrôles MSCOMCTL (ajoutées quand un TreeView, ListView... est posé sur un UserForm)
    references = projet.References
    for i in range(1, references.Count + 1):
        reference = references.Item(i)
        try:
            nom = reference.Name
            description = reference.Description
        except pythoncom.com_error:
            nom, description = "(référence manquante)", ""
        if nom.lower() in REFERENCES_MSCOMCTL:
            resultats.append(f"- Référence « {description or nom} » : contrôles MSCOMCTL "
                             "(TreeView, ListView, DTPicker...) indisponibles dans Office 64 bits.")

    if not resultats:
        return (f"Aucun problème 64 bits détecté dans « {classeur.Name} ».\n"
                "(Vérification par règles simples : Declare sans PtrSafe, handles en Long, MSCOMCTL. "
                "Lancez aussi vba_compile.)")
    return f"{len(resultats)} problème(s) 64 bits dans « {classeur.Name} » :\n" + "\n".join(resultats)
