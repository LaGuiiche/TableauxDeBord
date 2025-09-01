import pyautogui
import pytesseract
from pytesseract import Output
from PIL import Image, ImageGrab, ImageChops
import time
import traceback
import math
import difflib
import datetime
import winsound
import random
import keyboard  # nécessite lancement en admin
import sys
import os
import contextlib
with open(os.devnull, 'w') as fnull:
    with contextlib.redirect_stdout(fnull):
        import pygame

import xlrd
import datetime
import pyperclip
import xlwt
from xlutils.copy import copy as xl_copy

# ====== MOTEUR DE PAUSE ======
PAUSE_KEY = 'space'   # barre d'espace
QUIT_KEY  = 'q'

class SkipLine(Exception):
    """Exception pour passer proprement à la ligne suivante du fichier Excel."""
    pass

def _debounce_key(key):
    import time, keyboard
    while keyboard.is_pressed(key):
        time.sleep(0.05)

def pause_here(message="Pause – corrigez puis ESPACE pour reprendre", beep=True):
    """
    Met le script en pause jusqu'à ESPACE. Q = quitter complètement.
    Retourne quand il faut simplement reprendre le flux courant.
    """
    import time, sys
    try:
        if beep:
            # petit bip (ou gardez votre jouer_son_motus() si vous préférez)
            import winsound
            winsound.Beep(880, 180)
    except Exception:
        pass

    print("\n⏸️", message)
    print("   [ESPACE] reprendre  •  [Q] quitter")
    while True:
        if keyboard.is_pressed(PAUSE_KEY):
            _debounce_key(PAUSE_KEY)
            print("▶️ Reprise.\n")
            return
        if keyboard.is_pressed(QUIT_KEY):
            print("⛔ Arrêt demandé (Q).")
            sys.exit(0)
        time.sleep(0.05)

def pause_and_skip(message="Problème sur cette ligne – ESPACE pour passer à la suivante"):
    """
    Pause puis lève SkipLine pour que la boucle 'for ligne in ...' fasse un continue propre.
    """
    pause_here(message)
    raise SkipLine()
# ====== FIN MOTEUR DE PAUSE ======


# Ouvre le fichier Excel d'origine
fichier_excel = r"C:\Users\kguichard\Desktop\BotPlgExcel.xls"
wb = xlrd.open_workbook(fichier_excel, formatting_info=True)
ws = wb.sheet_by_index(0)

# Crée une copie modifiable
wb_modifiable = xl_copy(wb)
ws_modifiable = wb_modifiable.get_sheet(0)

# Style vert (pour marquer les lignes traitées)
style_vert = xlwt.easyxf('pattern: pattern solid, fore_colour light_green;')


# 📁 Chemin du fichier Excel
fichier_excel = r"C:\Users\kguichard\Desktop\BotPlgExcel.xls"


# 🧠 Traduction des mois anglais -> français
mois_traduction = {
    "january": "janvier", "february": "février", "march": "mars",
    "april": "avril", "may": "mai", "june": "juin", "july": "juillet",
    "august": "aout", "september": "septembre", "october": "octobre",
    "november": "novembre", "december": "décembre"
}

# 🎵 Initialisation de Pygame pour la lecture sonore
pygame.mixer.init()

# 📌 Configuration du chemin vers Tesseract OCR
pytesseract.pytesseract.tesseract_cmd = r"C:\Users\kguichard\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"

# 📅 Base de coordonnées (tu pourras compléter pour d'autres mois)
coordonnees_calendrier = {
    (2025, 9): {  # Septembre 2025
            1: (248, 397),
    2: (296, 398),
    3: (343, 398),
    4: (391, 398),
    5: (439, 398),
    6: (484, 397),
    7: (534, 397),
    8: (626, 399),
    9: (674, 398),
    10: (723, 399),
    11: (770, 398),
    12: (815, 398),
    13: (862, 398),
    14: (909, 398),
    15: (1004, 399),
    16: (1051, 400),
    17: (1098, 400),
    18: (1146, 400),
    19: (1192, 400),
    20: (1239, 399),
    21: (1284, 398),
    22: (1378, 399),
    23: (1426, 399),
    24: (1474, 400),
    25: (1521, 397),
    26: (1569, 398),
    27: (1613, 396),
    28: (1661, 397),
    29: (1757, 401),
    30: (1802, 399),
},
    (2025, 10): {  # Octobre 2025
        1: (263, 391), 2: (309, 389), 3: (347, 389), 4: (397, 388), 5: (441, 388),
        6: (535, 390), 7: (580, 390), 8: (629, 391), 9: (673, 390), 10: (723, 389),
        11: (766, 389), 12: (812, 388), 13: (904, 387), 14: (950, 388), 15: (996, 388),
        16: (1042, 388), 17: (1090, 388), 18: (1134, 389), 19: (1180, 391), 20: (1271, 391),
        21: (1316, 388), 22: (1363, 390), 23: (1408, 389), 24: (1458, 388), 25: (1503, 389),
        26: (1547, 389), 27: (1640, 390), 28: (1686, 388), 29: (1732, 387), 30: (1778, 388),
        31: (1826, 387),
    },
    (2025, 8): {  # Aout 2025
        1: (239, 358),   2: (286, 357),   3: (330, 358),   4: (424, 358),   5: (470, 360),
        6: (516, 359),   7: (562, 359),   8: (606, 359),   9: (655, 357),  10: (699, 357),
        11: (792, 358),  12: (838, 359),  13: (884, 360),  14: (929, 360),  15: (979, 359),
        16: (1022, 359), 17: (1068, 357), 18: (1161, 360), 19: (1208, 360), 20: (1252, 360),
        21: (1300, 362), 22: (1345, 360), 23: (1394, 358), 24: (1437, 359), 25: (1529, 360),
        26: (1575, 360), 27: (1621, 360), 28: (1666, 360), 29: (1712, 361), 30: (1763, 360),
        31: (1804, 359),
},
    # ➕ Ajoute ici d'autres mois si besoin
}

    # ➕ Ajoute ici d'autres mois si besoin

# 📍 Coordonnées des lettres alphabétiques pour le tri des noms d   'agents
coord_lettres = {
    'A': (589, 652),
    'B': (611, 649),
    'C': (630, 650),
    'D': (649, 650),
    'E': (669, 651),
    'F': (689, 651),
    'G': (707, 652),
    'H': (727, 652),
    'I': (747, 651),
    'J': (768, 651),
    'K': (788, 650),
    'L': (808, 650),
    'M': (829, 650),
    'N': (848, 650),
    'O': (870, 650),
    'P': (889, 649),
    'Q': (910, 650),
    'R': (930, 650),
    'S': (950, 651),
    'T': (970, 651),
    'U': (990, 650),
    'V': (1010, 650),  
    'W': (1029, 650),
    'X': (1049, 650),
    'Y': (1069, 651),
    'Z': (1089, 651),
}

# 📅 Coordonnées des 12 mois affichés dans l'interface (indexés de janvier à décembre)
coordonnees_mois = {
    "janvier": (1649, 205),
    "février": (1756, 180),
    "mars": (1861, 206),
    "avril": (1647, 253),
    "mai": (1753, 252),
    "juin": (1862, 252),
    "juillet": (1645, 300),
    "aout": (1755, 300),
    "septembre": (1863, 300),
    "octobre": (1645, 350),
    "novembre": (1750, 347),
    "décembre": (1859, 346),
}

# 🗺️ Dictionnaire de correspondance abrégés → nom complet
correspondance_stations = {
    "ARE": "TISSEO - ARENES",
    "EMP": "TISSEO - EMPALOT",
    "RAM": "TISSEO - RAMONVILLE",
    "BAS": "TISSEO - BASSO CAMBO",
    "BOR": "TISSEO - BORDEROUGE",
    "BPA": "TISSEO - BARRIERE DE PARIS",
    "BHX": "TISSEO - BORDEROUGE HOREX",
    "JJB": "TISSEO - JEAN JAURÈS B",
    "XPO": "TISSEO - PAUSES",
    "CAN": "TISSEO - CANAL DU MIDI",
    "CAP": "TISSEO - CAPITOLE",
    "ESQ": "TISSEO - ESQUIROL",
    "HXA": "TISSEO - BASSO HOREX",
    "JAR": "TISSEO - JEANNE D'ARC",
    "MAR": "TISSEO - MARENGO",
    "ARG": "TISSEO - ARGOULETS",
    "JOL": "TISSEO - JOLIMONT",
    "MIN": "TISSEO - MINIMES",
    "ITI": "TISSEO - ITINERANT",
    "TCO": "TISSEO - LES TROIS COCUS",
    "FLE": "TISSEO - FONTAINE LESTANG",
    "MER": "TISSEO - MERMOZ",
    "PAT": "TISSEO - PATTE D'OIE",
    "STA": "TISSEO - SAINT-AGNE",
    "REY": "TISSEO - REYNERIE",
    "XRA": "TISSEO - RAMONVILLE",
    "LVA": "TISSEO - LA VACHE",
    "XJO": "TISSEO - JOLIMONT",
    "CAR": "TISSEO - CARMES",
    "ROS": "TISSEO - ROSERAIE",
    "SAO": "TISSEO - SAOUZELONG",
    "SCY": "TISSEO - SAINT-CYPRIEN",
    "XAR": "TISSEO - ARENES",
    "XFA": "TISSEO - FACULTE DE PHARMACIE",
    "FAC": "TISSEO - FACULTE DE PHARMACIE",
    "XES": "TISSEO - ESQUIROL",
    "SMI": "TISSEO - SAINT-MICHEL",
    "BGR": "TISSEO - BALMA GRAMONT",
    "BAG": "TISSEO - BAGATELLE",
    "BEL": "TISSEO - BELLEFONTAINE",
    "HXB": "TISSEO - BORDEROUGE HOREX",
    "MUN": "TISSEO - MIRAIL-UNIVERSITE",
    "PDJ": "TISSEO - PALAIS DE JUSTICE",
    "RAN": "TISSEO - RANGUEIL",
    "FVE": "TISSEO - FRANCOIS VERDIER",
    # ➕ Ajouter les suivants ici
}

# 🔧 Fonction de recherche avec confiance adaptative + grayscale + image préchargée
def attendre_image_adaptatif_zone(img_obj, timeout=60, seuil_min=0.4, step=0.1, region=None):
    start = time.time()
    confidence = 1.0
    while time.time() - start < timeout:
        try:
            pos = pyautogui.locateOnScreen(img_obj, confidence=confidence, region=region, grayscale=True)
            if pos:
                return pos
        except Exception:
            pass
        confidence = max(confidence - step, seuil_min)
        time.sleep(0.05)
    print(f"❌ Image non trouvée {region}")
    return None

def emettre_bips(n=3, frequence=1000, duree=300, pause=0.5):
    for _ in range(n):
        winsound.Beep(frequence, duree)
        time.sleep(pause)

def verifier_sortie_forcee(touche='q'):
    if keyboard.is_pressed(touche):
        print(f"⛔ Sortie manuelle demandée via la touche '{touche.upper()}'")
        emettre_bips(n=2, frequence=700, duree=500)
        sys.exit(0)  # <-- à la place de exit()

def bouger_souris_dans_zone_jusqua_changement(zone1, zone2, timeout=15):
    x1, y1, x2, y2 = zone1
    image_ref_zone2 = ImageGrab.grab(bbox=zone2).convert("RGB")
    t0 = time.time()

    while time.time() - t0 < timeout:
        verifier_sortie_forcee()
        x = random.randint(x1, x2)
        y = random.randint(y1, y2)
        pyautogui.moveTo(x, y, duration=0)
        time.sleep(0.01)

        image_actuelle = ImageGrab.grab(bbox=zone2).convert("RGB")
        diff = ImageChops.difference(image_ref_zone2, image_actuelle)
        if diff.getbbox():
            print("✅ Station chargée !")
            return True

    return False

def get_coordonnees_jour(mois, annee, jour):
    try:
        return coordonnees_calendrier[(annee, mois)][jour]
    except KeyError:
        raise ValueError(f"Coordonnées introuvables pour le {jour}/{mois}/{annee}")

# 🔧 Chercher une image dans la colonne de la souris
def chercher_dans_colonne_capturee(image_path, hauteur_y=(200, 900), largeur_colonne=50, marge_x=50, confidence=0.9):
    """
    Capture une colonne verticale autour de la position actuelle et cherche une image à l’intérieur.
    """
    x, _ = pyautogui.position()
    gauche = x - marge_x
    haut = hauteur_y[0]
    largeur = largeur_colonne
    hauteur = hauteur_y[1] - hauteur_y[0]
    
    # Capture de la colonne
    print(f"📸 Capture de la colonne x={gauche} → x={gauche + largeur}, y={haut} → y={haut + hauteur}")
    zone_capture = (gauche, haut, gauche + largeur, haut + hauteur)
    image_capturee = ImageGrab.grab(bbox=zone_capture)

    # Recherche dans cette image
    try:
        position_locale = pyautogui.locate(image_path, image_capturee, confidence=confidence)
        if position_locale:
            # Conversion en coordonnées écran
            x_resultat = gauche + position_locale.left + position_locale.width // 2
            y_resultat = haut + position_locale.top + position_locale.height // 2
            print(f"✅ Image trouvée à l’écran à ({x_resultat}, {y_resultat})")
            return x_resultat, y_resultat
        else:
            print("❌ Image non trouvée dans la colonne capturée.")
            return None
    except Exception as e:
        print(f"⚠️ Erreur pendant la recherche dans la capture : {e}")
        return None



def jouer_son_motus(nom_agent=None, nom_station=None, image_vacation=None, jour=None, mois=None, annee=None):
    """
    Joue le son 'Motus' et loggue l'erreur (agent, station, vacation, date) si les infos sont fournies.
    """
    try:
        # --- Log erreur si les infos sont disponibles ---
        if nom_agent and nom_station and image_vacation and jour and mois and annee:
            try:
                gerer_erreur_planif(
                    nom_agent,
                    nom_station,
                    image_vacation,
                    f"{jour:02d}/{mois:02d}/{annee}"
                )
            except Exception as log_err:
                print(f"⚠️ Impossible d'enregistrer l'erreur : {log_err}")

        # --- Lecture du son Motus ---
        son = pygame.mixer.Sound(r"C:\Users\kguichard\Downloads\motus-boule-noire.mp3")
        son.play()
        while pygame.mixer.get_busy():  # Attend la fin du son
            time.sleep(0.1)
    except Exception as e:
        print(f"⚠️ Erreur lors de la lecture du son Motus : {e}")

def jouer_son_pasdestationspasdhoraire():
    try:
        son = pygame.mixer.Sound(r"C:\Users\kguichard\Downloads\10-mario-died.mp3")
        son.play()
        while pygame.mixer.get_busy():  # Attend la fin du son
            time.sleep(0.1)
    except Exception as e:
        print(f"⚠️ Erreur lors de la lecture du son : {e}")

def gerer_erreur_planif(nom_agent, nom_station, image_vacation, jour):
    pyautogui.press("enter")

    import os
    from datetime import datetime

    # Extraire le nom du fichier image sans extension
    nom_image = os.path.basename(image_vacation).split(".")[0]

    # Convertir "18/08/2025" en "18 Août"
    try:
        date_obj = datetime.strptime(jour, "%d/%m/%Y")
        jour_formate = date_obj.strftime("%-d %B").capitalize()
    except:
        jour_formate = jour  # fallback si erreur

    # Nettoyer le nom de station
    nom_station_nettoye = nom_station.split("-")[-1].strip().capitalize()

    # Format propre du nom d'agent
    nom_agent_formate = nom_agent.title()

    # Ligne finale
    ligne = f"{jour_formate}, {nom_agent_formate}, {nom_station_nettoye}, {nom_image}\n"

    with open("C:/Users/kguichard/Documents/mon_planning_bot/erreurs_planif.txt", "a", encoding="utf-8") as f:
        f.write(ligne)

    print("🚨 Erreur enregistrée :", ligne.strip())

from PIL import Image, ImageOps
import numpy as np
import cv2

def trouver_image(petite_image_pil, grande_image_pil, seuil=0.95):
    """Retourne True si petite_image est trouvée dans grande_image"""
    # Convertir en format utilisable par OpenCV
    petite = cv2.cvtColor(np.array(petite_image_pil), cv2.COLOR_RGB2GRAY)
    grande = cv2.cvtColor(np.array(grande_image_pil), cv2.COLOR_RGB2GRAY)

    result = cv2.matchTemplate(grande, petite, cv2.TM_CCOEFF_NORMED)
    min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)

    return max_val >= seuil

def ctrl_click(x, y, delay=0.05):
    """Effectue un Ctrl+clic fiable avec maintien et relâchement propre."""
    pyautogui.keyDown('ctrl')
    time.sleep(0.18)
    pyautogui.mouseDown(x, y)
    time.sleep(delay)  # laisse le clic actif un court instant
    pyautogui.mouseUp(x, y)
    pyautogui.keyUp('ctrl')
    time.sleep(0.18)

def attendre_image_stable(img_path, region, duree_stabilite=1.75, timeout=60, interval=0.2, seuil=0.9):
    """
    Attend que l'image soit présente et reste stable pendant 'duree_stabilite' secondes.
    """
    print(f"🕒 Attente image stable {duree_stabilite} sec...")
    t0 = time.time()
    debut_stabilite = None

    while time.time() - t0 < timeout:
        verifier_sortie_forcee()
        try:
            pos = pyautogui.locateOnScreen(img_path, region=region, confidence=seuil, grayscale=True)
        except pyautogui.ImageNotFoundException:
            pos = None

        if pos:
            if debut_stabilite is None:
                debut_stabilite = time.time()
            elif time.time() - debut_stabilite >= duree_stabilite:
                print("✅ Image stable.")
                return pos
        else:
            debut_stabilite = None  # Réinitialise si l’image disparaît

        time.sleep(interval)

    print(f"⛔ Image non stable ")
    return None

def jouer_son_fin():
    try:
        son = pygame.mixer.Sound(r"C:\Users\kguichard\Downloads\fin_travail.mp3")  # mets le chemin de ton son de fin
        son.play()
        while pygame.mixer.get_busy():
            time.sleep(0.1)
    except Exception as e:
        print(f"⚠️ Erreur lors de la lecture du son de fin : {e}")


lignes_valides = []
for ligne in range(ws.nrows):
    donnee_A = ws.cell_value(ligne, 0)
    parts = donnee_A.strip().split()
    if parts:
        lignes_valides.append(ligne)
    else:
        print(f"⚠️ Ligne {ligne + 1} ignorée : colonne A vide ou invalide.")


# 🔍 Étape préliminaire : vérifier toutes les images nécessaires
images_vacations_manquantes = set()
stations_non_reconnues = set()
derniere_station = None
nb_vacations_selectionnees = 0


for ligne in lignes_valides:
    try:
        donnee_A = ws.cell_value(ligne, 0)
        donnee_B = ws.cell_value(ligne, 1)
        donnee_C = ws.cell_value(ligne, 2)

        # Skip lignes déjà traitées
        xf_index = ws.cell_xf_index(ligne, 0)
        xf = wb.xf_list[xf_index]
        if xf.background.pattern_colour_index == 42:
            continue

        parts = donnee_A.strip().split()
        station_abregee = parts[0][:3].upper()
        horaires = parts[-1]

        if station_abregee not in correspondance_stations:
            stations_non_reconnues.add(station_abregee)
            continue

        image_path = f"C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/{horaires.replace(':','').replace('-', '')}.png"
        if not os.path.exists(image_path):
            images_vacations_manquantes.add(image_path)

    except Exception as e:
        print(f"⚠️ Erreur lors de la vérification préliminaire ligne {ligne + 1} : {e}")
        continue


# 🚨 Si des stations inconnues ou images manquantes, on arrête tout
if stations_non_reconnues or images_vacations_manquantes:
    print("\n⛔ Le script a été interrompu avant exécution pour les raisons suivantes :")

    if stations_non_reconnues:
        print("❗ Stations non reconnues :")
        for s in sorted(stations_non_reconnues):
            print(f"  - {s}")

    if images_vacations_manquantes:
        print("❗ Images de vacation manquantes :")
        for img in sorted(images_vacations_manquantes):
            print(f"  - {img}")

    jouer_son_pasdestationspasdhoraire()
    sys.exit("⛔ Arrêt forcé : ressources manquantes.")


wb = xlrd.open_workbook(fichier_excel, formatting_info=True)
ws = wb.sheet_by_index(0)

wb_modifiable = xl_copy(wb)
ws_modifiable = wb_modifiable.get_sheet(0)

style_vert = xlwt.easyxf('pattern: pattern solid, fore_colour light_green;')

for ligne in range(ws.nrows):
    while True:  # 👈 permet de RETENTER la même ligne après une pause

        try:
            # 🟩 Vérifie si la ligne est déjà verte
            xf_index = ws.cell_xf_index(ligne, 0)
            xf = wb.xf_list[xf_index]
            if xf.background.pattern_colour_index == 42:  # 42 = light green
                break

            # ✅ Sinon on traite la ligne normalement
            donnee_A = ws.cell_value(ligne, 0)
            donnee_B = ws.cell_value(ligne, 1)
            donnee_C = ws.cell_value(ligne, 2)

            # Traitement colonne A
            parts = donnee_A.strip().split()
            if not parts:
                break

            station_abregee = parts[0][:3].upper()
            horaires = parts[-1]

            if station_abregee not in correspondance_stations:
                raise ValueError(f"Station inconnue : {station_abregee}")

            nom_station = correspondance_stations[station_abregee]
            image_vacation = f"C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/{horaires.replace(':','').replace('-', '')}.png"

            date_tuple = xlrd.xldate_as_tuple(donnee_B, wb.datemode)
            annee, mois, jour = date_tuple[0:3]
            mois_cible_nom = mois_traduction[datetime.date(annee, mois, jour).strftime("%B").lower()]

            nom_agent = donnee_C.strip().upper()

            reutiliser_station = (nom_station == derniere_station)

            # Si on change de station "logiquement", on réinitialise le lot
            if not reutiliser_station:
                batch_lignes = []
                station_en_cours = nom_station

                try:

            # --- Étape 1 : clic sur 'raz.png
                    verifier_sortie_forcee()
                    print("⌛ Clic sur le logo Plateforme...")
                    zone_raz = (255, 0, 198, 183)
                    img_raz = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/raz.png")

                    pos = attendre_image_adaptatif_zone(img_raz, region=zone_raz)
                    if pos:
                        pyautogui.click(pyautogui.center(pos), duration=0.01)
                    else:
                        print("⚠️ Plateorme non trouvée à l'écran")
                        # 🔊 Lecture du son de Motus (boule noire)
                        jouer_son_motus()
                        pause_and_skip("Allez sur plateforme puis ESPACE pour passer à la ligne suivante")
                except Exception as e:
                    print("⚠️ Plateorme non trouvée à l'écran")
                    traceback.print_exc()
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("Allez sur plateforme puis ESPACE pour passer à la ligne suivante")


    # --- Attente image 'attente1.png'
                try:
                    verifier_sortie_forcee()
                    print("⌛ Attente chargement de Plateforme...")
                    zone_attente = (345, 197, 1283, 760)
                    img_attente = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/attente1.png")

                    pos = attendre_image_adaptatif_zone(img_attente, timeout=20, region=zone_attente)
                    if not pos:
                        print("⛔ Allez sur plateforme puis ESPACE pour passer à la ligne suivante")
                        # 🔊 Lecture du son de Motus (boule noire)
                        jouer_son_motus()
                        pause_and_skip("⛔ Allez sur plateforme puis ESPACE pour passer à la ligne suivante")
                except Exception as e:
                    print("⛔ Allez sur plateforme puis ESPACE pour passer à la ligne suivante")
                    traceback.print_exc()
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("⛔ Allez sur plateforme puis ESPACE pour passer à la ligne suivante")


    # --- Étape 2 : clic sur 'stations.png'
                try:
                    verifier_sortie_forcee()
                    print("🔎 Clic sur le logo Stations")
                    zone_stations = (0, 3, 176, 139)
                    img_stations = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/stations.png")

                    pos = attendre_image_adaptatif_zone(img_stations, region=zone_stations)
                    if pos:
                        pyautogui.click(pyautogui.center(pos), duration=0.01)
                    else:
                        print("⛔ Stations introuvable.")
                        pause_and_skip("Allez sur plateforme puis ESPACE pour passer à la ligne suivante")
                except Exception as e:
                    print("⚠️ Erreur pendant l'étape 2 :")
                    traceback.print_exc()
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("Allez sur stations puis ESPACE pour passer à la ligne suivante")

    # --- Attente image 'attente2.png'
                try:
                    verifier_sortie_forcee()
                    print("⌛ Attente image 'Sites à planifier' En haut au milieu...")
                    zone_attente = (829, 95, 245, 87)
                    img_attente = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/attente2.png")

                    pos = attendre_image_adaptatif_zone(img_attente, timeout=20, region=zone_attente)
                    if not pos:
                        print("⌛ Attente image 'Sitesà planifier' En haut au milieu...")
                        # 🔊 Lecture du son de Motus (boule noire)
                        jouer_son_motus()
                        pause_and_skip("Allez sur stations puis ESPACE pour passer à la ligne suivante")
                except Exception as e:
                    print("⌛ Attente image 'Sitesà planifier' En haut au milieu...")
                    traceback.print_exc()
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("Allez sur stations puis ESPACE pour passer à la ligne suivante")


        # --- Étape 1.5 : Ouverture du sélecteur de mois ---
                try:
                    verifier_sortie_forcee()
                    print("📅 Ouverture du sélecteur de mois ")

        # Clic direct sur le bouton d'ouverture du sélecteur
                    pyautogui.click(1635, 136, duration=0.01)
                    time.sleep(0.750)

        # Clic direct sur le mois souhaité
                    print(f"🗓️ Sélection du mois")
                    if mois_cible_nom.lower() in coordonnees_mois:
                        x, y = coordonnees_mois[mois_cible_nom.lower()]
                        pyautogui.click(x, y, duration=0.01)
                        time.sleep(0.250)
                    else:
                        print(f"⛔ Mois '{mois_cible_nom}' non trouvé dans la base.")
                        jouer_son_motus()
                        pause_and_skip("Choisir le bon mois puis ESPACE pour passer à la ligne suivante")

                except Exception as e:
                    print("⚠️ Erreur pendant la sélection du mois :")
                    traceback.print_exc()
                    jouer_son_motus()
                    pause_and_skip("Choisir le bon mois puis ESPACE pour passer à la ligne suivante")


        # --- Étape 3 et 4 : saisie du nom de station avec vérification visuelle ---
                try:
                    verifier_sortie_forcee()
                    print("🔎 Ecrire le nom de la station ...")

                    # Zone de détection de la barre de saisie
                    zone_saisie = (110, 123, 555, 154)  # Ajustable si besoin

                    # Vérifie présence image 'recherche_stations2.png'
                    zone_detection_img = (0, 0, 550, 500)
                    img_stations = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/recherche_stations2.png")
                    pos = attendre_image_adaptatif_zone(img_stations, region=zone_detection_img)

                    if not pos:
                        jouer_son_motus()
                        pause_and_skip("Dans stations il faut 'Rechercher' à coté de Exporter avec la fleche orange puis ESPACE pour passer à la suite")

                    # Clique sur le champ plusieurs fois pour s'assurer qu'il est actif
                    for _ in range(3):
                        pyautogui.click(139, 139, duration=0.02)
                        time.sleep(0.1)

                    max_essais = 2
                    succes = False

                    for tentative in range(1, max_essais + 1):
                        print(f"⌨️ Tentative de collage {tentative}...")

                        # Capture avant écriture
                        image_avant = ImageGrab.grab(bbox=zone_saisie).convert("RGB")

                        # Coller le nom de station
                        pyperclip.copy(nom_station)
                        pyautogui.click(139, 139, duration=0.02)
                        time.sleep(0.2)
                        pyautogui.hotkey("ctrl", "v")
                        time.sleep(0.6)

                        # Capture après écriture
                        image_apres = ImageGrab.grab(bbox=zone_saisie).convert("RGB")

                        # Si rien n'a changé, on recommence 1 fois
                        if ImageChops.difference(image_avant, image_apres).getbbox() is not None:
                            pyautogui.doubleClick(140, 204, duration=0.02)
                            succes = True
                            break
                        else:
                            pause_and_skip("Ecrire le nom de la station puis ESPACE pour passer à la suite")
                            time.sleep(0.5)

                    if not succes:
                        print("⛔ Hotkey ou collage non fonctionnel après plusieurs essais.")
                        pyautogui.click(139, 139, duration=0.02)
                        time.sleep(0.2)
                        pyautogui.write(nom_station, interval=0.05)
                        time.sleep(0.5)
                        pyautogui.doubleClick(140, 204, duration=0.02)
                        succes = True

                except Exception as e:
                    print("⚠️ Erreur pendant l’écriture du nom de station :")
                    traceback.print_exc()
                    jouer_son_motus()
                    pause_and_skip("Ecrire le nom de la station puis ESPACE pour passer à la suite")



        # --- Étape 5 Attente image 'MoisOuvert.png'
                try:
                    verifier_sortie_forcee()
                    print("⌛ Attente chargement ouverture de station")
                    zone_attente = (826, 305, 615, 75)
                    img_attente = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/MoisOuvert.png")

                    pos = attendre_image_adaptatif_zone(img_attente, timeout=60, region=zone_attente)
                    if not pos:
                        print("⛔ La station n'a pas chargée dans les temps (60s) ")
                        # 🔊 Lecture du son de Motus (boule noire)
                        jouer_son_motus()
                        pause_and_skip("Ecrire le nom de la station puis ESPACE pour passer à la suite")
                except Exception as e:
                    print("⛔ La station n'a pas chargée dans les temps (60s) ")
                    traceback.print_exc()
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("Ecrire le nom de la station puis ESPACE pour passer à la suite")

                derniere_station = nom_station

            else:
                print(f"🔁 Même station détectée ({nom_station}), étapes 1 à 5 sautées.")
        
    # --- Étape 6 : Bouger dans zone1 tant que zone2 ne change pas ---
            print("⌛ Attente de voir si station est active")

            zone1 = (451, 502, 1578, 922)
            zone2 = (832, 320, 1441, 375)  # x, y, x+largeur, y+hauteur

            if not bouger_souris_dans_zone_jusqua_changement(zone1, zone2, timeout=60):
                print("❌ Aucun changement détecté dans zone2.")
                # 🔊 Lecture du son de Motus (boule noire)
                jouer_son_motus()
                pause_and_skip("Vérifier si la station est chargée. ESPACE pour passer à la suite")

    # --- Étape 7 : Sélection du jour dans le calendrier (test en dur pour août 2025) ---
            print("📅 Sélection du jour à planifier")

    # Simulation d'un jour choisi (par Excel plus tard)

            try:
                verifier_sortie_forcee()
                x, y = get_coordonnees_jour(mois, annee, jour)
                print(f"🖱️ Va sur le jour demandé")
                pyautogui.moveTo(x, y)
                time.sleep(0.01)
            except Exception as e:
                print(f"⛔ Erreur lors de la sélection du jour : {e}")
                # 🔊 Lecture du son de Motus (boule noire)
                jouer_son_motus()
                pause_and_skip("Vacation's' mal séléctionnées. ESPACE pour passer à la suite")


            # --- Étape 8 : recherche de la vacation dans la colonne actuelle ---
            try:
                verifier_sortie_forcee()
                print("📅 Sélection de la vacation ")

                coord = chercher_dans_colonne_capturee(
                    image_path=image_vacation,
                    largeur_colonne=80,
                    marge_x=22,
                    hauteur_y=(200, 900),
                    confidence=0.95
                )

                if coord:
                    print("🎯 Ctrl + clic")
                    ctrl_click(coord[0], coord[1])
                    nb_vacations_selectionnees += 1
                    print("🎯 Vacation sélectionnée ")
                    # ➕ On ajoute la ligne au lot de la station en cours
                    if ligne not in batch_lignes:
                        batch_lignes.append(ligne)
                else:
                    print(f"❌ Aucune vacation trouvée dans la colonne capturée pour l'image : {image_vacation}")
                # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pyautogui.keyUp('ctrl')
                    pause_and_skip("Vacation non trouvée. ESPACE pour passer à la suite")

            except SkipLine:
                # Laisse remonter pour que la boucle passe à la ligne suivante
                raise
            except Exception as e:
                print("⚠️ Erreur pendant la sélection de la/les vacation(s) :")
                traceback.print_exc()
                jouer_son_motus()
                pause_and_skip("Vacations mal sélectionnées. Ajustez et ESPACE pour passer à la suite")
            finally:
                # Par sûreté : s'assurer que Ctrl est relâché dans TOUS les cas
                try:
                    pyautogui.keyUp('ctrl')
                except Exception:
                    pass


            station_prochaine = None
            if ligne + 1 < ws.nrows:
                donnee_prochaine = ws.cell_value(ligne + 1, 0).strip()
                if donnee_prochaine:
                    station_abregee_prochaine = donnee_prochaine.split()[0][:3].upper()
                    if station_abregee_prochaine in correspondance_stations:
                        station_prochaine = correspondance_stations[station_abregee_prochaine]

            # 🎯 Si même station → continuer à boucler sans affecter maintenant
            if station_prochaine == nom_station:
                print(f"🔁 Vacation sur la même station ({nom_station}), on continue sans affecter pour le moment.")
                break  # on revient au début de la boucle, sans passer à l'étape d'affectation


            # 👇 Clic droit sur la dernière vacation sélectionnée
            pyautogui.rightClick(coord[0], coord[1])

            if nb_vacations_selectionnees > 1:
                time.sleep(0.25)
                pyautogui.press('up', presses=2)
                print("🎯 Plusieurs vacations sélectionnées → accès par ↑↑")
                pyautogui.press("Enter")
            else:
                time.sleep(0.25)
                pyautogui.press('down', presses=2)
                print("🎯 Une seule vacation sélectionnée → accès par ↓↓")
                pyautogui.press("Enter")

                print("📌 Fin de la séquence pour cette station → affectation de l'agent.")
                nb_vacations_selectionnees = 0  # ✅ reset après affectation de la station 
                derniere_station = None  # 🔄 force la reprise à Étape 1 au prochain tour

                # 👉 Très important : sortir du while True pour attaquer la ligne suivante




            # --- Attente image 'attente3.png'
            try:
                verifier_sortie_forcee()
                print("⌛ Attente apparition des lettres ...")
                zone_attente = (547, 593, 633, 132)
                img_attente = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/attente3.png")

                pos = attendre_image_adaptatif_zone(img_attente, timeout=20, region=zone_attente)
                if not pos:
                    print("⛔ L'image 'attente3.png' n'est jamais apparue.")
                    # 🔊 Lecture du son de Motus (boule noire)
                    jouer_son_motus()
                    pause_and_skip("Attendre l'apparition des lettres. ESPACE pour passer à la suite")
            except Exception as e:
                print("⚠️ Erreur pendant l’attente de 'attente3.png' :")
                traceback.print_exc()
                # 🔊 Lecture du son de Motus (boule noire)
                jouer_son_motus()
                pause_and_skip("Attendre l'apparition des lettres. ESPACE pour passer à la suite")


            # --- Étape 9 : Clic sur la lettre de tri selon le nom de l'agent ---
            try:
                verifier_sortie_forcee()
                print("🔡 Sélection du nom de l'agent")

                # Récupération de la première lettre du nom d'agent
                premiere_lettre = nom_agent[0].upper()

                # Vérification dans le dictionnaire
                if premiere_lettre in coord_lettres:
                    x, y = coord_lettres[premiere_lettre]
                    pyautogui.click(x, y, duration=0.02)
                    pyautogui.press("enter")
                    print(f"✅ Clic sur la lettre '{premiere_lettre}'")
                else:
                    print(f"⛔ Lettre '{premiere_lettre}' non trouvée dans les coordonnées.")
                    jouer_son_motus()
                    pause_and_skip("ACliquer sur la bonne lettre. ESPACE pour passer à la suite")

            except Exception as e:
                print("⚠️ Erreur pendant élection du nom de l'agent")
                traceback.print_exc()
                jouer_son_motus()
                pause_and_skip("Attendre l'apparition des lettres. ESPACE pour passer à la suite")


            # --- Étape 10 : Écriture du nom de l'agent ---
            try:
                verifier_sortie_forcee()
                print("✍️ Écriture du nom de l'agent dans la barre de recherche")
                
                # Zone à surveiller pour détecter si le texte change
                zone_detection_img  = (0, 103, 324, 159)
                img_zone_agent = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/chargement_agents.png")

                zone_saisie_texte = (12, 162, 296, 200)
                # Recherche de l'image pour s'assurer qu'on est bien dans l'étape
                pos = attendre_image_adaptatif_zone(img_zone_agent, region=zone_detection_img, timeout=20)

                if not pos:
                    print("⛔ La liste des agents ne sont pas apparus")
                    jouer_son_motus()
                    pause_and_skip("Attendre l'apparition des agents. ESPACE pour passer à la suite")

                # Clic dans la zone de saisie
                pyautogui.click(31, 180, duration=0.01)
                time.sleep(0.2)

                max_essais = 2
                succes = False

                for tentative in range(1, max_essais + 1):
                    print(f"⌨️ Tentative de collage {tentative}...")

                    # Capture avant
                    image_avant = ImageGrab.grab(bbox=zone_saisie_texte).convert("RGB")

                    # Coller le nom via presse-papier
                    pyperclip.copy(nom_agent)
                    pyautogui.click(31, 180, duration=0.05)
                    time.sleep(0.2)
                    pyautogui.hotkey("ctrl", "v")
                    time.sleep(0.5)
                    pyautogui.moveTo(767,62,duration=0.1)

                    # Capture après
                    image_apres = ImageGrab.grab(bbox=zone_saisie_texte).convert("RGB")

                    if ImageChops.difference(image_avant, image_apres).getbbox() is not None:
                        print(f"✔️ Texte collé détecté : {nom_agent}")
                        succes = True
                        break
                    else:
                        print("❌ Aucun changement détecté après collage.")
                        time.sleep(0.3)

                # Si collage n’a pas fonctionné, taper le texte manuellement
                if not succes:
                    print("⌨️ Passage à la saisie clavier du nom...")
                    pyautogui.click(pyautogui.center(pos), duration=0.05)
                    time.sleep(0.2)
                    pyautogui.write(nom_agent, interval=0.05)
                    time.sleep(0.3)
                    pyautogui.moveTo(767,62,duration=0.1)

                # Validation finale
                pyautogui.doubleClick(76, 247, duration=0.05)
                print("✔️ Vacation affectée")
                ws_modifiable.write(ligne, 0, ws.cell_value(ligne, 0), style_vert)
                wb_modifiable.save(fichier_excel)  # sauve au fil de l’eau

            except Exception as e:
                print("⚠️ L'agent n'a pas été écris")
                traceback.print_exc()
                jouer_son_motus()
                pause_and_skip("Ecrire le nom de l'agent. ESPACE pour passer à la suite")


            # --- Étape 11.1 : Gérer la fenêtre "affectation1" ---
                    # --- Étape 11.2 : Gérer la fenêtre "affectation2" ---
            try:
                verifier_sortie_forcee()
                print("🔎 Attendre les bloquant d'affectation")

                img_aff2 = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/ignorer.png")
                zone_aff2 = (782, 446, 224, 96)
                pos_aff2 = attendre_image_adaptatif_zone(img_aff2, region=zone_aff2, timeout=3)

                if pos_aff2:
                    print("✅ Affectation détectée")
                    pyautogui.click(810, 486,duration=0.1)
                    time.sleep(0.5)
                    pyautogui.click(1086,609,duration=0.1)
                    time.sleep(0.5)

            except Exception as e:
                print("⚠️ Erreur lors de la détection d'Affectation")
                traceback.print_exc()


            try:
                verifier_sortie_forcee()
                print("🔎 Attendre les bloquant d'affectation")

                img_aff1 = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/affectation1.png")
                zone_aff1 = (949, 515, 198, 75)
                pos_aff1 = attendre_image_adaptatif_zone(img_aff1, region=zone_aff1, timeout=3)

                if pos_aff1:
                    print("✅ Affectation 2 détectée")
                    pyautogui.click(809, 486,duration=0.1)
                    time.sleep(0.5)

            except Exception as e:
                print("⚠️ Erreur lors de la détection d'Affectation 2 :")
                traceback.print_exc()


            # --- Étape 11.2 : Gérer la fenêtre "affectation2" ---
            try:
                verifier_sortie_forcee()
                print("🔎 Attendre les bloquant d'affectation")

                img_aff2 = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/affectation2.png")
                zone_aff2 = (773, 390, 361, 187)
                pos_aff2 = attendre_image_adaptatif_zone(img_aff2, region=zone_aff2, timeout=3)

                if pos_aff2:
                    print("✅ Affectation 3 détectée → clic sur Entrée")
                    pyautogui.click(1002, 544,duration=0.1)
                    pyautogui.moveTo(767,62,duration=0.1)
                    time.sleep(0.5)

            except Exception as e:
                print("⚠️ Erreur lors de la détection d'Affectation 3:")
                traceback.print_exc()


            # --- Étape 11.3 : Gestion de ErreurPlanif (si erreur bloquante) ---
            try:
                pyautogui.moveTo(767,62,duration=0.1)
                verifier_sortie_forcee()
                print("🔎 Étape 11.3 : Vérification d'ErreurPlanif...")
                
                img_err = Image.open("C:/Users/kguichard/Documents/mon_planning_bot/images/boutoncomete/ErreurPlanif.png")
                zone_err = (696, 357, 513, 275)
                pos_err = attendre_image_adaptatif_zone(img_err, region=zone_err, timeout=2)

                pos_err = pyautogui.locateOnScreen(
                    img_err,
                    region=zone_err,
                    confidence=0.90,   # 🔥 seuil élevé pour limiter les faux positifs
                    grayscale=True
                )

                if pos_err:
                    print("❌ Erreur de planification détectée")
                    gerer_erreur_planif(nom_agent, nom_station, image_vacation, jour)
                    raise Exception("Erreur planif")

            except Exception as e:
                print("⚠️ Étape 11.3 : Gestion d'erreur terminée")

            if ligne == lignes_valides[-1]:
                print("\n✅ Dernière ligne traitée.")
                jouer_son_fin()

                # Sauvegarde du fichier avec les lignes coloriées en vert
                wb_modifiable.save(fichier_excel)

                chemin_erreurs = "C:/Users/kguichard/Documents/mon_planning_bot/erreurs_planif.txt"
                if os.path.exists(chemin_erreurs):
                    os.startfile(chemin_erreurs)
                else:
                    print("✅ Aucun échec de planification détecté.")
            
                break

            # --- Étape 5 Attente image 'MoisOuvert.png'
            try:
                print("⌛ Attente de voir si station est active")


                zone1 = (451, 502, 1578, 922)          # zone de mouvement
                zone2 = (832, 320, 1441, 375)          # petit bandeau qui change quand le mois est ouvert

                if not bouger_souris_dans_zone_jusqua_changement(zone1, zone2, timeout=60):
                    print("❌ Aucun changement détecté dans zone2.")
                    jouer_son_motus()
                    pause_and_skip("Vérifier si la station est chargée. ESPACE pour passer à la suite")
                else:
                    print("✅ Changement détecté dans zone2 → station active (équivalent MoisOuvert).")

                    # 🟩 Valider en vert TOUTES les lignes de la station courante
                    for l in batch_lignes:
                        ws_modifiable.write(l, 0, ws.cell_value(l, 0), style_vert)
                    wb_modifiable.save(fichier_excel)

                    # 🔄 Recharger le fichier Excel pour que 'ws' voie bien les lignes vertes
                    wb = xlrd.open_workbook(fichier_excel, formatting_info=True)
                    ws = wb.sheet_by_index(0)
                    wb_modifiable = xl_copy(wb)
                    ws_modifiable = wb_modifiable.get_sheet(0)

                    # 🔄 Reset du contexte
                    derniere_station = None
                    station_en_cours = None
                    nb_vacations_selectionnees = 0
                    batch_lignes = []

                    # ➰ Repart au début du while True : la ligne deviendra "déjà verte" → break → ligne suivante
                    print("[FLOW] Station validée → continue (haut du while) → break (ligne suivante).")
                    continue


            except SkipLine:
                print(f"⏭️ Ligne {ligne+1} passée sur demande.")
                break


        except Exception:
            # Erreur inattendue → on BOUCLE sur la même ligne après correction
            traceback.print_exc()
            jouer_son_motus()
            pause_here("Corrigez puis ESPACE pour RETENTER cette ligne (Q pour quitter)")
            continue  # relance le while True pour RETENTER la même ligne


# 💾 Sauvegarde du fichier avec les lignes coloriées en vert
wb_modifiable.save(fichier_excel)

chemin_erreurs = "C:/Users/kguichard/Documents/mon_planning_bot/erreurs_planif.txt"
if os.path.exists(chemin_erreurs):
    os.startfile(chemin_erreurs)
else:
    print("✅ Aucun échec de planification détecté.")



