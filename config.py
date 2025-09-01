import os

# 📁 Chemin du fichier Excel
fichier_excel = r"C:\\Users\\kguichard\\Desktop\\BotPlgExcel.xls"

# 📌 Chemin vers l'exécutable Tesseract OCR
# À utiliser comme: pytesseract.pytesseract.tesseract_cmd = tesseract_cmd
tesseract_cmd = r"C:\\Users\\kguichard\\AppData\\Local\\Programs\\Tesseract-OCR\\tesseract.exe"

# 📁 Dossier contenant les images nécessaires au bot
dossier_images = r"C:\\Users\\kguichard\\Documents\\mon_planning_bot\\images\\boutoncomete"

# 📝 Chemin du fichier des erreurs de planification
chemin_erreurs = r"C:\\Users\\kguichard\\Documents\\mon_planning_bot\\erreurs_planif.txt"

# 🧠 Traduction des mois anglais -> français
mois_traduction = {
    "january": "janvier", "february": "février", "march": "mars",
    "april": "avril", "may": "mai", "june": "juin", "july": "juillet",
    "august": "aout", "september": "septembre", "october": "octobre",
    "november": "novembre", "december": "décembre"
}

# 📅 Base de coordonnées du calendrier
coordonnees_calendrier = {
    (2025, 9): {
        1: (248, 397), 2: (296, 398), 3: (343, 398), 4: (391, 398), 5: (439, 398),
        6: (484, 397), 7: (534, 397), 8: (626, 399), 9: (674, 398), 10: (723, 399),
        11: (770, 398), 12: (815, 398), 13: (862, 398), 14: (909, 398),
        15: (1004, 399), 16: (1051, 400), 17: (1098, 400), 18: (1146, 400),
        19: (1192, 400), 20: (1239, 399), 21: (1284, 398), 22: (1378, 399),
        23: (1426, 399), 24: (1474, 400), 25: (1521, 397), 26: (1569, 398),
        27: (1613, 396), 28: (1661, 397), 29: (1757, 401), 30: (1802, 399),
    },
    (2025, 10): {
        1: (263, 391), 2: (309, 389), 3: (347, 389), 4: (397, 388), 5: (441, 388),
        6: (535, 390), 7: (580, 390), 8: (629, 391), 9: (673, 390), 10: (723, 389),
        11: (766, 389), 12: (812, 388), 13: (904, 387), 14: (950, 388), 15: (996, 388),
        16: (1042, 388), 17: (1090, 388), 18: (1134, 389), 19: (1180, 391),
        20: (1271, 391), 21: (1316, 388), 22: (1363, 390), 23: (1408, 389),
        24: (1458, 388), 25: (1503, 389), 26: (1547, 389), 27: (1640, 390),
        28: (1686, 388), 29: (1732, 387), 30: (1778, 388), 31: (1826, 387),
    },
    (2025, 8): {
        1: (239, 358), 2: (286, 357), 3: (330, 358), 4: (424, 358), 5: (470, 360),
        6: (516, 359), 7: (562, 359), 8: (606, 359), 9: (655, 357), 10: (699, 357),
        11: (792, 358), 12: (838, 359), 13: (884, 360), 14: (929, 360),
        15: (979, 359), 16: (1022, 359), 17: (1068, 357), 18: (1161, 360),
        19: (1208, 360), 20: (1252, 360), 21: (1300, 362), 22: (1345, 360),
        23: (1394, 358), 24: (1437, 359), 25: (1529, 360), 26: (1575, 360),
        27: (1621, 360), 28: (1666, 360), 29: (1712, 361), 30: (1763, 360),
        31: (1804, 359),
    },
}

# 📍 Coordonnées des lettres pour le tri des noms d'agents
coord_lettres = {
    'A': (589, 652), 'B': (611, 649), 'C': (630, 650), 'D': (649, 650),
    'E': (669, 651), 'F': (689, 651), 'G': (707, 652), 'H': (727, 652),
    'I': (747, 651), 'J': (768, 651), 'K': (788, 650), 'L': (808, 650),
    'M': (829, 650), 'N': (848, 650), 'O': (870, 650), 'P': (889, 649),
    'Q': (910, 650), 'R': (930, 650), 'S': (950, 651), 'T': (970, 651),
    'U': (990, 650), 'V': (1010, 650), 'W': (1029, 650), 'X': (1049, 650),
    'Y': (1069, 651), 'Z': (1089, 651),
}

# 📅 Coordonnées des 12 mois affichés dans l'interface
coordonnees_mois = {
    "janvier": (1649, 205), "février": (1756, 180), "mars": (1861, 206),
    "avril": (1647, 253), "mai": (1753, 252), "juin": (1862, 252),
    "juillet": (1645, 300), "aout": (1755, 300), "septembre": (1863, 300),
    "octobre": (1645, 350), "novembre": (1750, 347), "décembre": (1859, 346),
}

