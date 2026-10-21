from __future__ import annotations

import os
import re
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

from .partage import PARTAGE_DEFAUT

if os.name == "nt":
    _APP = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming")) / "PlanningGoulard"
    CONFIG_PATH = _APP / "config.toml"
    STATE_DIR = Path(os.environ.get("LOCALAPPDATA", _APP)) / "PlanningGoulard"
else:
    CONFIG_PATH = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")) / "goulard-planning" / "config.toml"
    STATE_DIR = Path(os.environ.get("XDG_STATE_HOME", Path.home() / ".local" / "state")) / "goulard-planning"

DEFAULT_CONFIG = """\
# Planning Goulard — réglages
# Le fichier est relu à chaque démarrage de l'application.

# Dossier racine : tous les « Planning *.ods » en dessous sont proposés.
# Un nouveau mois est créé dans « plannings <année> » sous ce dossier.
dossier = "~/Documents/Goulard"

# Dossier de publication (facultatif, direction). Quand tu valides un planning
# avec « P », le fichier du mois y est recopié : c'est ce dossier que lisent les
# postes salariés (« planning-cli »). Laissé commenté : « Plannings » dans le
# dossier partagé du magasin (réglage partage ci-dessous).
#   Windows : dossier_publication = 'Z:\\Plannings'
#   Linux   : dossier_publication = "/mnt/serveur/plannings"
# dossier_publication = ""

# Dossier partagé du magasin (poste OMARCHY, réseau local) : plannings publiés
# (sous-dossier Plannings, lu par les postes salariés) et mises à jour des applis
# (sous-dossier Logiciels). Laissé commenté : le partage partagecal du poste
# OMARCHY. Plusieurs chemins possibles, essayés dans l'ordre ; [] = aucun partage.
#   Windows : partage = ['\\\\OMARCHY\\partagecal']
#   Linux   : partage = ["smb://omarchy.local/partagecal"]
# partage = []

# Alarme hebdomadaire (heures). Au-delà : rouge. Pile dessus : signalé.
alarme_heures = 35
# Au-delà de cette durée sur une journée, un avertissement est levé.
max_heures_jour = 10

# Windows : taille du texte dans Windows Terminal (pris en compte au lancement suivant).
# Laissé commenté : 10 pour Planning Goulard, taille habituelle du terminal pour planning-cli.
# taille_police = 10

# Pause déjeuner déduite des journées plus longues que le seuil.
pause_minutes = 60
pause_si_journee_superieure_a = 6   # heures

# Direction : peut aller partout, pas de limite d'heures, pas d'alarme.
direction = []

# Personnes qui peuvent dépasser 35h sans que ce soit une anomalie
# (heures affichées normalement, pas d'alarme).
hors_alarme = []

# Surnoms utilisés dans les feuilles → nom complet
[alias]


# Abréviation écrite quand une personne présente sur plusieurs rayons
# (Prénom, Prénom, Prénom…) travaille dans un autre rayon ce jour-là.
# Sans entrée ici, l'abréviation est apprise des fichiers existants.
[abreviations]
"Beaux Arts" = "BA"
"Sciences Humaines" = "SH"
"Littérature" = "Litté"
"Bandes dessinées" = "BD"
"Caisse Jeunesse" = "Jeunesse"
"Jeunesse" = "Jeunesse"
"Caisse Mirabeau" = "Mirabeau"
"Parascolaire" = "Parasco"

# Journées de communication : sans horaire, elles comptent pour ce qui
# manque à la personne pour atteindre ses 35h dans la semaine.
complement_35h = ["COM", "COMM", "Communication"]

# Réunions éditeurs, ventes extérieures : durée connue après coup.
# Sans horaire : « +? » sur le total, mais ce n'est pas une anomalie.
duree_variable = ["Réunion", "Vent ext", "Vente"]

# Raccourcis de saisie (fenêtre ouverte par Entrée sur une case) : la lettre
# tapée seule est remplacée par le texte. Majuscules et minuscules diffèrent.
# Suivie d'un horaire (« R 14-17 »), elle donne « Réunion 14h-17h ».
[raccourcis]
j = "10-19"     # journée complète
o = "10-18"     # ouverture
f = "11-19"     # fermeture
c = "CONGES"
r = "REPOS"
R = "Réunion"
v = "Vent ext"
C = "COM"
F = "FERIE"     # jour férié non travaillé
a = "ARRET"     # arrêt : rien d'écrit, la ligne passe au remplaçant (discret)

# Couleur d'un rayon dans l'appli. Sans entrée ici, chaque rayon prend une
# couleur du thème proche de celle du tableur, jamais la même qu'un autre.
# Noms : rouge, orange, jaune, vert, cyan, bleu, magenta, rose, ocre, anis,
# "vert d'eau", violet, gris — ou un code « #rrggbb ».
[couleurs]
# "Parascolaire" = "cyan"
# "Jeunesse" = "rose"

# Journées COM fixes, reportées dans la 1re semaine de chaque nouveau mois
# (touche n) : personne = jour de la semaine. Écrit « COM » + ses horaires habituels
# de ce jour-là ; un horaire ajouté (« jeudi 11-19 ») ne sert que si elle n'en a pas.
[com]


# Paquets cadeaux (fêtes) : un rayon par stand, ajouté en bas du tableau dans
# les semaines de la période — à la création du mois (touche n) ou avec K.
# Chaque stand reçoit des lignes « à pourvoir » : Entrée sur le nom pour y
# mettre la personne embauchée, a pour une ligne de plus.
[paquets]
stands = []
lignes = 2
du = "1/12"
au = "31/12"

# Heures comptées pour une journée notée sans horaire (sinon : « ? », non compté).
[forfaits]
# COM = 7
# "Réunion" = 3
# "Vent ext" = 8
"""


RACCOURCIS = {"j": "10-19", "o": "10-18", "f": "11-19", "c": "CONGES", "r": "REPOS",
              "R": "Réunion", "v": "Vent ext", "C": "COM", "F": "FERIE", "a": "ARRET"}


@dataclass
class Config:
    dossier: Path = Path.home() / "Documents" / "Goulard"
    alarme_heures: float = 35
    max_heures_jour: float = 10
    taille_police: int | None = None   # Windows Terminal (profil de l'appli) ; None = défaut de l'appli
    pause_minutes: int = 60
    pause_seuil_minutes: int = 6 * 60
    direction: list[str] = field(default_factory=lambda: [])
    hors_alarme: list[str] = field(default_factory=lambda: [])
    alias: dict[str, str] = field(default_factory=dict)
    abreviations: dict[str, str] = field(default_factory=dict)
    forfaits: dict[str, float] = field(default_factory=dict)
    variables: list[str] = field(default_factory=lambda: ["reunion", "vent"])
    complement: set[str] = field(default_factory=lambda: {"com", "comm", "communication"})
    raccourcis: dict[str, str] = field(default_factory=lambda: dict(RACCOURCIS))
    couleurs: dict[str, str] = field(default_factory=dict)
    com: dict[str, tuple[int, str]] = field(default_factory=dict)   # personne → (jour, horaire)
    paquets_stands: list[str] = field(default_factory=lambda: [])
    paquets_lignes: int = 2
    paquets_du: tuple[int, int] = (1, 12)    # (jour, mois)
    paquets_au: tuple[int, int] = (31, 12)
    cumul_depuis: tuple[int, int] = (1, 1)   # (jour, mois) : début du cumul des congés dans le récap
    mon_rayon: str | None = None   # planning-cli : rayon affiché au démarrage ("" = toute la librairie)
    dossier_publication: Path | None = None   # direction : dossier partagé où « Publier » (P) recopie le mois
    partage: list[str] = field(default_factory=lambda: list(PARTAGE_DEFAUT))   # dossier partagé du magasin

    @property
    def paquets_rayons(self) -> list[str]:
        return [f"Paquets {s}" for s in self.paquets_stands]


def load_config() -> Config:
    if not CONFIG_PATH.exists():
        CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
        CONFIG_PATH.write_text(DEFAULT_CONFIG, encoding="utf-8")
    text = CONFIG_PATH.read_text(encoding="utf-8")
    if not re.search(r"(?m)^\[couleurs\]", text):
        # réglages créés par une version précédente : on ajoute la section, commentée
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Couleur d'un rayon"):DEFAULT_CONFIG.index("# Heures comptées")]
        text = text.rstrip("\n") + "\n\n" + block.rstrip("\n") + "\n"
        CONFIG_PATH.write_text(text, encoding="utf-8")
    m = re.search(r"(?m)^\[raccourcis\]\n((?:[^\[\n].*\n|\n)*)", text)
    if m and not re.search(r"(?m)^F\s*=", m.group(1)):
        # réglages d'une version précédente : on ajoute F (jour férié) après le dernier raccourci
        last = list(re.finditer(r"(?m)^[^#\s].*=.*\n", m.group(1)))
        at = m.start(1) + (last[-1].end() if last else 0)
        text = text[:at] + 'F = "FERIE"     # jour férié non travaillé\n' + text[at:]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    m = re.search(r"(?m)^\[raccourcis\]\n((?:[^\[\n].*\n|\n)*)", text)
    if m and not re.search(r"(?m)^a\s*=", m.group(1)):
        # réglages d'une version précédente : on ajoute a (arrêt) après le dernier raccourci
        last = list(re.finditer(r"(?m)^[^#\s].*=.*\n", m.group(1)))
        at = m.start(1) + (last[-1].end() if last else 0)
        text = text[:at] + 'a = "ARRET"     # arrêt : rien d\'écrit, la ligne passe au remplaçant (discret)\n' + text[at:]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    if not re.search(r"(?m)^\[com\]", text):
        # réglages d'une version précédente : section ajoutée à la fin
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Journées COM fixes"):DEFAULT_CONFIG.index("# Heures comptées")]
        text = text.rstrip("\n") + "\n\n" + block.rstrip("\n") + "\n"
        CONFIG_PATH.write_text(text, encoding="utf-8")
    if not re.search(r"(?m)^\[paquets\]", text):
        # réglages d'une version précédente : section ajoutée à la fin
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Paquets cadeaux"):DEFAULT_CONFIG.index("# Heures comptées")]
        text = text.rstrip("\n") + "\n\n" + block.rstrip("\n") + "\n"
        CONFIG_PATH.write_text(text, encoding="utf-8")
    m = re.search(r'(?m)^\[paquets\]\n(?:(?!\[).*\n)*?au\s*=\s*"14/01"', text)
    if m:
        # ancienne période par défaut (jusqu'au 14 janvier) : les paquets se font en décembre
        text = text[:m.end() - 7] + '"31/12"' + text[m.end():]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    if not re.search(r"(?m)^hors_alarme\s*=", text):
        # avant la première section, sinon la clé appartiendrait à cette section
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Personnes qui peuvent"):DEFAULT_CONFIG.index("# Surnoms")]
        m = re.search(r"(?m)^direction\s*=.*\n", text) or re.search(r"(?m)^\[", text)
        at = m.end() if m and m.group(0).startswith("direction") else (m.start() if m else len(text))
        text = text[:at] + "\n" + block.rstrip("\n") + "\n" + text[at:]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    if "dossier_publication" not in text:
        # réglages d'une version précédente : documentation ajoutée (commentée) après « dossier = … »
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Dossier de publication"):DEFAULT_CONFIG.index("# Alarme hebdomadaire")]
        m = re.search(r"(?m)^dossier\s*=.*\n", text)
        at = m.end() if m else 0
        text = text[:at] + "\n" + block.rstrip("\n") + "\n\n" + text[at:]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    if not re.search(r"(?m)^#?\s*partage\s*=", text):
        # réglages d'une version précédente : documentation ajoutée (commentée) après la publication
        block = DEFAULT_CONFIG[DEFAULT_CONFIG.index("# Dossier partagé du magasin"):DEFAULT_CONFIG.index("# Alarme hebdomadaire")]
        m = re.search(r"(?m)^#?\s*dossier_publication\s*=.*\n", text)
        at = m.end() if m else 0
        text = text[:at] + "\n" + block.rstrip("\n") + "\n" + text[at:]
        CONFIG_PATH.write_text(text, encoding="utf-8")
    data = tomllib.loads(text)
    cfg = Config()
    cfg.dossier = Path(os.path.expanduser(data.get("dossier", str(cfg.dossier))))
    cfg.alarme_heures = float(data.get("alarme_heures", cfg.alarme_heures))
    cfg.max_heures_jour = float(data.get("max_heures_jour", cfg.max_heures_jour))
    try:
        if "taille_police" in data:
            cfg.taille_police = max(6, min(30, int(data["taille_police"])))
    except (TypeError, ValueError):
        pass
    cfg.pause_minutes = int(data.get("pause_minutes", cfg.pause_minutes))
    cfg.pause_seuil_minutes = int(float(data.get("pause_si_journee_superieure_a", 6)) * 60)
    cfg.direction = list(data.get("direction", cfg.direction))
    cfg.hors_alarme = list(data.get("hors_alarme", cfg.hors_alarme))
    cfg.alias = dict(data.get("alias", {}))
    cfg.abreviations = dict(data.get("abreviations", {}))
    from .model import norm
    cfg.forfaits = {norm(k): float(v) for k, v in data.get("forfaits", {}).items()}
    if "duree_variable" in data:
        cfg.variables = [norm(k) for k in data["duree_variable"]]
    if "complement_35h" in data:
        cfg.complement = {norm(k) for k in data["complement_35h"]}
    if "raccourcis" in data:
        cfg.raccourcis = {str(k).strip(): str(v).strip() for k, v in data["raccourcis"].items()}
    cfg.couleurs = {str(k): str(v) for k, v in data.get("couleurs", {}).items()}
    from .model import DAYS
    jours = {norm(d): i for i, d in enumerate(DAYS)}
    for name, value in data.get("com", {}).items():
        # « jeudi 11-19 » : jour, puis l'horaire (facultatif)
        day, _sep, hours = str(value).strip().partition(" ")
        d = jours.get(norm(day))
        if d is not None:
            cfg.com[str(name).strip()] = (d, hours.strip())
    paq = data.get("paquets", {})
    cfg.paquets_stands = [str(x).strip() for x in paq.get("stands", cfg.paquets_stands) if str(x).strip()]
    cfg.paquets_lignes = max(1, int(paq.get("lignes", cfg.paquets_lignes)))
    for attr, key in (("paquets_du", "du"), ("paquets_au", "au")):
        m = re.fullmatch(r"\s*(\d{1,2})\s*/\s*(\d{1,2})\s*", str(paq.get(key, "")))
        if m:
            setattr(cfg, attr, (int(m.group(1)), int(m.group(2))))
    m = re.fullmatch(r"\s*(\d{1,2})\s*/\s*(\d{1,2})\s*", str(data.get("cumul_conges_depuis", "")))
    if m:
        cfg.cumul_depuis = (int(m.group(1)), int(m.group(2)))
    if "mon_rayon" in data:
        cfg.mon_rayon = str(data["mon_rayon"]).strip()
    if "partage" in data:
        v = data["partage"]
        cfg.partage = [str(x) for x in (v if isinstance(v, list) else [v]) if str(x).strip()]
    if data.get("dossier_publication"):
        cfg.dossier_publication = Path(os.path.expanduser(str(data["dossier_publication"])))
    return cfg


def set_value(key: str, value: str) -> None:
    """Retient un réglage simple (clé du haut du fichier, avant la première section)."""
    load_config()
    text = CONFIG_PATH.read_text(encoding="utf-8")
    line = f"{key} = '" + str(value).replace("'", "") + "'"
    if re.search(rf"(?m)^{key}\s*=", text):
        text = re.sub(rf"(?m)^{key}\s*=.*$", lambda _m: line, text, count=1)
    else:
        # avant la première section et le commentaire qui la présente
        m = re.search(r"(?m)^(?:#.*\n)*\[", text)
        at = m.start() if m else len(text)
        text = text[:at] + line + "\n\n" + text[at:]
    CONFIG_PATH.write_text(text, encoding="utf-8")


def set_dossier(dossier) -> None:
    """Retient le dossier des plannings dans les réglages."""
    import re
    load_config()
    text = CONFIG_PATH.read_text(encoding="utf-8")
    # chaîne TOML littérale : les \ des chemins Windows restent tels quels
    line = "dossier = '" + str(dossier).replace("'", "") + "'"
    text = re.sub(r"(?m)^dossier\s*=.*$", lambda _m: line, text, count=1)
    CONFIG_PATH.write_text(text, encoding="utf-8")


def dossier_for(path) -> Path:
    """Dossier racine à retenir pour un fichier : le parent de « plannings AAAA » s'il existe."""
    parent = Path(path).absolute().parent
    if re.match(r"(?i)^plannings?\s+\d{4}$", parent.name):
        return parent.parent
    return parent
