"""Pont entre la page mobile (JavaScript) et le moteur de Planning Goulard.

Tout passe en JSON : la page n'interprète rien elle-même, les heures, renvois, alarmes et
contrôles viennent du même code que l'appli PC.
"""

import datetime as dt
import json
import os
from collections import Counter

from planning_goulard import config as _config
from planning_goulard import ops
from planning_goulard.model import (CONGES, DAYS, DAYS_SHORT, HEURES, RENVOI, Planning, christmas_sunday,
                                    fmt_minutes, french_holidays, norm)

DOSSIER = os.environ.get("PLANNING_MOBILE_DOSSIER", "/tmp/plannings")
plan = None
cfg = None
historique: list[bytes] = []   # contenu du fichier avant chaque saisie (Annuler)


def charger(nom: str, data, toml: str | None) -> str:
    """Ouvre un planning (octets du .ods) avec les réglages donnés (texte de config.toml)."""
    os.makedirs(DOSSIER, exist_ok=True)
    chemin = os.path.join(DOSSIER, os.path.basename(nom))
    with open(chemin, "wb") as f:
        f.write(bytes(data))
    return ouvrir(chemin, toml)


def ouvrir(chemin: str, toml: str | None) -> str:
    """Ouvre un planning déjà écrit dans le système de fichiers de Pyodide."""
    global plan, cfg
    _config.CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    _config.CONFIG_PATH.write_text(toml or "", encoding="utf-8")
    cfg = _config.load_config()
    plan = Planning(chemin, cfg)
    historique.clear()
    return etat()


def saisir(semaine: int, ligne: int, jour: int, texte: str) -> str:
    """Écrit une case (comme Entrée dans l'appli PC) et renvoie le planning recalculé."""
    week = plan.weeks[semaine]
    row = next(r for r in week.rows if r.r == ligne)
    historique.append(plan.doc.to_bytes())
    messages = ops.set_cell(plan, week, row, jour, texte)
    return etat(messages)


def octets() -> bytes:
    """Contenu du fichier tel qu'il serait enregistré (à envoyer dans le Drive)."""
    return plan.doc.to_bytes()


def enregistre() -> str:
    """Le fichier vient d'être enregistré : plus rien à annuler ni à enregistrer."""
    historique.clear()
    return etat()


def annuler() -> str | None:
    """Revient à l'état d'avant la dernière saisie."""
    global plan
    if not historique:
        return None
    with open(plan.path, "wb") as f:
        f.write(historique.pop())
    plan = Planning(plan.path, cfg)
    return etat()


def _cellule(c):
    out = {"t": c.text.strip(), "k": c.kind}
    if c.kind == RENVOI:
        out["ray"] = c.rayon
    if c.kind == CONGES and not c.leave:
        out["ferie"] = True
    n = norm(c.text)
    if any(n.startswith(v) for v in cfg.variables):
        out["var"] = "vent" if n.startswith("vent") else "reunion"
    if n in cfg.complement:
        out["com"] = True
    return out


def _habituels(rows) -> list[str]:
    """Horaires les plus fréquents de la personne sur le mois (boutons de saisie rapide)."""
    keys = {k for r in rows for k in r.keys}
    count = Counter()
    for w in plan.weeks:
        for r in w.rows:
            if r.single in keys:
                count.update(c.text.strip() for c in r.cells.values() if c.kind == HEURES)
    return [t for t, _n in count.most_common(4)]


def _semaine(w, feries):
    days = []
    for d in sorted(w.day_cols):
        date = w.date(d)
        filled = any(r.cells.get(d) and r.cells[d].text.strip() for r in w.rows)
        days.append({
            "d": d, "court": DAYS_SHORT[d], "long": DAYS[d],
            "date": f"{date.day}/{date.month:02d}" if date else "",
            "iso": date.isoformat() if date else None,
            "ferie": feries.get(date) if date else None,
            "visible": d < 6 or filled or christmas_sunday(date),
        })
    rows = []
    for r in w.rows:
        rows.append({
            "r": r.r, "rayon": r.rayon, "nom": r.name.strip(), "cles": r.keys,
            "direction": bool(r.keys) and all(plan.people.is_direction(k) for k in r.keys),
            "renvois": r.relays_only, "vide": r.placeholder,
            "cases": {str(d): _cellule(c) for d, c in r.cells.items()},
        })
    personnes = {}
    for key, pw in w.persons.items():
        alarm = not pw.direction and not pw.exempt and pw.total > cfg.alarme_heures * 60
        personnes[key] = {
            "nom": pw.name, "total": pw.total, "totalTxt": fmt_minutes(pw.total),
            "jours": {str(d): m for d, m in pw.minutes.items()},
            "inconnu": {str(d): t for d, t in pw.unknown.items()},
            "direction": pw.direction, "horsAlarme": pw.exempt, "alarme": alarm,
            "pile": not pw.direction and pw.total == cfg.alarme_heures * 60,
            "habituels": _habituels(pw.rows),
        }
    return {
        "n": w.number, "titre": w.title, "label": w.label, "conges": w.conges,
        "debut": w.start.isoformat() if w.start else None,
        "jours": days, "lignes": rows, "personnes": personnes,
        "notes": w.note_text,
        "controles": [{"niveau": i.level, "personne": i.person, "jour": i.day, "message": i.message}
                      for i in w.issues],
    }


def etat(messages=None) -> str:
    feries = {}
    if plan.year:
        for y in (plan.year - 1, plan.year, plan.year + 1):
            feries.update(french_holidays(y))
    couleurs = {}
    for name, bg in plan.rayon_colors.items():
        c = cfg.couleurs.get(name, "")
        couleurs[name] = c if c.startswith("#") else bg
    return json.dumps({
        "titre": plan.title,
        "fichier": os.path.basename(plan.path),
        "aujourdhui": dt.date.today().isoformat(),
        "rayons": couleurs,
        "abreviations": {n: plan.rayons.abbreviation(n) for n in plan.rayons.names},
        "semaines": [_semaine(w, feries) for w in plan.weeks],
        "direction": [norm(d) for d in cfg.direction],
        "raccourcis": cfg.raccourcis,
        "annulable": bool(historique),
        "modifs": len(historique),
        "messages": messages or [],
    }, ensure_ascii=False)
