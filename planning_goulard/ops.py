"""Modifications du planning, en respectant les habitudes déjà en place."""

from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import subprocess
import time
from collections import Counter
from pathlib import Path

from .config import STATE_DIR, Config
from .model import (CONGES, DAYS, DAYS_SHORT, HEURES, MONTHS, PLACEHOLDER, REPOS, RENVOI, AUTRE, VIDE,
                    Planning, Row, Week, classify, month_of_filename, normalize_input, norm)
from .ods import OdsDoc, Sheet, q


class Locked(Exception):
    pass


def lock_path(path: str) -> Path:
    p = Path(path)
    return p.with_name(f".~lock.{p.name}#")


def is_locked(path: str) -> bool:
    p = Path(path)
    # LibreOffice : .~lock.<nom>#  ·  Excel : ~$<nom>
    return lock_path(path).exists() or p.with_name(f"~${p.name}").exists()


# ---------------------------------------------------------------------------
# Saisie d'une cellule
# ---------------------------------------------------------------------------

def set_cell(plan: Planning, week: Week, row: Row, day: int, raw: str, propagate=True) -> list[str]:
    """Écrit une case. Le titre de la semaine suit les congés de la personne : prénom ajouté
    entre parenthèses au premier jour de congé, retiré quand elle n'en a plus."""
    person = row.single if (row.single and not row.placeholder
                            and not plan.people.is_direction(row.single)) else None
    had = on_leave(week, person) if person else False
    messages = _set_cell(plan, week, row, day, raw, propagate)
    if person:
        w = fresh_week(plan, week)
        now = on_leave(w, person)
        if now != had and title_conges(plan, w, person, row.name.strip(), now):
            plan.reparse()
            messages.append(f"titre de la semaine : {row.name.strip()} {'ajouté(e) aux' if now else 'retiré(e) des'} congés")
    return messages


def _set_cell(plan: Planning, week: Week, row: Row, day: int, raw: str, propagate=True) -> list[str]:
    value = normalize_input(raw, plan.rayons)
    cell = classify(value, plan.rayons)
    col = week.day_cols[day]
    week.sheet.set(row.r, col, value, plan.style_for(week, row, cell))
    messages = []
    if propagate and norm(value) in WHOLE_DAY:
        n = fill_day(plan, week, day, value, skip=row)
        if n:
            messages.append(f"{value} sur toute la colonne ({n} case{'s' * (n > 1)})")
        plan.reparse()
        return messages
    key = row.single
    if propagate and key and cell.kind in (HEURES, REPOS, CONGES):
        for other in week.rows:
            if other is row or other.single != key:
                continue
            oc = other.cells.get(day)
            if oc is None or oc.kind == VIDE:
                continue  # ligne secondaire laissée vide les autres jours (ex. Caisse Jeunesse)
            if cell.kind == HEURES:
                if other.rayon == row.rayon:
                    continue
                # deux créneaux distincts dans la même journée : on garde
                if oc.kind == HEURES and (oc.end <= cell.start or cell.end <= oc.start):
                    continue
                new = plan.rayons.abbreviation(row.rayon) if row.rayon else ""
            else:
                new = value
            if norm(new) == norm(oc.text):
                continue
            nc = classify(new, plan.rayons)
            week.sheet.set(other.r, col, new, plan.style_for(week, other, nc))
            messages.append(f"{other.rayon} → {new or 'vide'}")
    plan.reparse()
    return messages


WHOLE_DAY = ("ferie", "fermeture")   # jour férié, magasin fermé : toute la colonne


def fill_day(plan: Planning, week: Week, day: int, value: str, skip: Row | None = None) -> int:
    """Écrit « value » dans tout le jour, comme dans les plannings faits à la main : sauf la
    direction et les lignes secondaires vides ce jour-là (ex. Caisse Jeunesse)."""
    col = week.day_cols[day]
    multi = Counter(r.single for r in week.rows if r.single)
    n = 0
    for other in week.rows:
        if other is skip or (other.keys and all(plan.people.is_direction(k) for k in other.keys)):
            continue
        oc = other.cells.get(day)
        if (oc is None or oc.kind == VIDE) and multi[other.single] > 1:
            continue
        if oc is not None and norm(oc.text) == norm(value):
            continue
        week.sheet.set(other.r, col, value, plan.style_for(week, other, classify(value, plan.rayons)))
        n += 1
    return n


def set_title(plan: Planning, week: Week, title: str):
    week.sheet.set(week.title_r, 0, title.strip())
    plan.reparse()


def shift_weeks(plan: Planning, sheets: list[str], days: int):
    """Décale de `days` jours les dates du titre des semaines nommées (congés gardés)."""
    for w in plan.weeks:
        if w.sheet.name in sheets and w.start:
            w.sheet.set(w.title_r, 0, title_for(w.start + dt.timedelta(days=days), w.conges))
    plan.reparse()


def set_notes(week: Week, text: str):
    """Notes sous le tableau : une ligne de texte par ligne du tableur, en colonne B.

    Seules les lignes changées sont réécrites ; le reste de la feuille n'est pas touché."""
    from .ods import MAX_COLS
    sheet = week.sheet
    lines = [line.rstrip() for line in text.rstrip().split("\n")] if text.strip() else []
    current = dict(week.note_rows)
    last = max([week.notes_start + len(lines) - 1] + [r for r, _ in week.note_rows])
    if last >= sheet.nrows:
        raise ValueError("la feuille n'a pas assez de lignes sous le tableau")
    for i, r in enumerate(range(week.notes_start, last + 1)):
        want = lines[i] if i < len(lines) else ""
        if want == current.get(r, ""):
            continue
        for c in range(MAX_COLS):
            if c != week.note_col and sheet.text(r, c).strip():
                sheet.set(r, c, "")
        sheet.set(r, week.note_col, want)
    week.note_rows = [(week.notes_start + i, t) for i, t in enumerate(lines) if t.strip()]


def title_for(start: dt.date, conges: list[str] | None = None) -> str:
    end = start + dt.timedelta(days=5)
    t = f"SEMAINE DU {start.day}/{start.month:02d} AU {end.day}/{end.month:02d}"
    if conges:
        t += f" ({','.join(conges)})"
    return t


# ---------------------------------------------------------------------------
# Congés : titre de la semaine, date de fin, suite sur le mois suivant
# ---------------------------------------------------------------------------

def fresh_week(plan: Planning, week: Week) -> Week:
    """La même semaine après une relecture du planning (les objets Week sont recréés)."""
    return next((w for w in plan.weeks if w.sheet.name == week.sheet.name), week)


def on_leave(week: Week, key: str | None) -> bool:
    return bool(key) and any(c.leave for row in week.rows if row.single == key for c in row.cells.values())


def title_conges(plan: Planning, week: Week, key: str, name: str, present: bool) -> bool:
    """Ajoute (present) ou retire un prénom de la liste des congés du titre. True si changé."""
    title = week.title
    m = re.search(r"\(([^)]*)\)?\s*$", title)
    group = m.group(1) if m else ""
    names = [p.strip() for p in group.split(",") if p.strip()]
    if present == any(plan.people.key(n) == key for n in names):
        return False
    names = names + [name] if present else [n for n in names if plan.people.key(n) != key]
    out = (title[: m.start()] if m else title).rstrip()
    if names:
        out += f" ({(', ' if ', ' in group else ',').join(names)})"
    week.sheet.set(week.title_r, 0, out)
    return True


def plan_last_day(plan: Planning) -> dt.date | None:
    starts = [w.start for w in plan.weeks if w.start]
    return max(starts) + dt.timedelta(days=6) if starts else None


def parse_end_date(text: str, start: dt.date) -> dt.date | None:
    """Date de fin tapée après un congé : « 17/10 », « 17 », « 17 octobre », « samedi »…
    Vide : le jour même. Toujours le jour même ou après."""
    t = norm(text).replace("’", "'")
    t = re.sub(r"^(jusqu'?\s*(au|a|à)?|au|le)\s*", "", t).strip()
    if not t:
        return start
    m = re.search(r"(\d{1,2})\s*/\s*(\d{1,2})(?:\s*/\s*(\d{2,4}))?", t)
    try:
        if m:
            d, mo = int(m.group(1)), int(m.group(2))
            y = int(m.group(3)) if m.group(3) else start.year
            y += 2000 if y < 100 else 0
            date = dt.date(y, mo, d)
            if not m.group(3) and date < start:
                date = dt.date(y + 1, mo, d)  # « 3/01 » tapé en décembre
            return date if start <= date <= start + dt.timedelta(days=200) else None
        months = [norm(x) for x in MONTHS]
        m = re.fullmatch(r"(?:\w+\s+)?(\d{1,2})(?:\s+([a-z]+))?", t)
        if m:
            d = int(m.group(1))
            if m.group(2):
                mo = next((i + 1 for i, x in enumerate(months) if x.startswith(m.group(2)[:3])), None)
                if mo is None:
                    return None
                date = dt.date(start.year, mo, d)
                return date if date >= start else dt.date(start.year + 1, mo, d)
            date = dt.date(start.year, start.month, d) if d >= start.day else None
            if date is None:  # « 3 » le 28 : le 3 du mois suivant
                nxt = (start.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
                date = nxt.replace(day=d)
            return date
    except ValueError:
        return None
    jours = [norm(x) for x in DAYS]
    word = t.split()[0]
    wd = next((i for i, j in enumerate(jours) if len(word) >= 3 and j.startswith(word)), None)
    if t in ("fin de semaine", "fin semaine", "semaine"):
        wd = 5
    if wd is not None:
        # le jour même de la semaine (« mercredi » tapé un mercredi) : celui de la semaine d'après
        return start + dt.timedelta(days=(wd - start.weekday()) % 7 or 7)
    return None


def fill_leave(plan: Planning, key: str, rayon: str | None, after: dt.date, end: dt.date,
               value: str = "CONGES") -> tuple[int, list[int]]:
    """Met « value » sur les jours de la personne, du lendemain de « after » à « end » inclus,
    dans ce planning (dimanche seulement s'il était rempli ; férié, fermeture et congés déjà
    notés laissés tels quels). Renvoie (cases écrites, numéros des semaines touchées)."""
    n, weeks = 0, []
    day = after + dt.timedelta(days=1)
    while day <= end:
        w = next((w for w in plan.weeks if w.start and w.start <= day <= w.start + dt.timedelta(days=6)), None)
        d = (day - w.start).days if w else None
        rows = [r for r in w.rows if r.single == key and d in r.cells] if w else []
        if rows:
            # la ligne où la personne a quelque chose ce jour-là, dans le même rayon de préférence
            row = max(rows, key=lambda r: (r.cells[d].kind != VIDE, r.rayon == rayon,
                                           sum(c.kind == HEURES for c in r.cells.values())))
            c = row.cells[d]
            if not ((d == 6 and c.kind == VIDE) or c.kind == CONGES):
                set_cell(plan, w, row, d, value)
                n += 1
                if w.number not in weeks:
                    weeks.append(w.number)
        day += dt.timedelta(days=1)
    return n, weeks


PENDING = re.compile(r"(Congés|Arrêt) de (.+?) jusqu'au (\d{1,2})/(\d{1,2})/(\d{4})"
                     r"(?:, remplacée? ?(?:\(e\))? par ([^(]+?))?\s*\(suite", re.I)

CONGE, ARRET = "conges", "arret"


def pending_note(kind: str, name: str, end: dt.date, repl: str | None = None) -> str:
    what = "Arrêt" if kind == ARRET else "Congés"
    by = f", remplacé(e) par {repl}" if repl else ""
    return f"{what} de {name} jusqu'au {end:%d/%m/%Y}{by} (suite reportée à la création du mois suivant)"


def add_note(week: Week, line: str):
    text = week.note_text.rstrip()
    if line in text.split("\n"):
        return
    set_notes(week, f"{text}\n{line}" if text else line)


def pending_leave(plan: Planning) -> dict[str, tuple[str, str, dt.date, str | None]]:
    """Absences qui débordent sur le mois suivant, notées sous un tableau :
    clé → (congés|arret, nom, fin, remplaçant)."""
    out = {}
    for w in plan.weeks:
        for _r, text in w.note_rows:
            for m in PENDING.finditer(text):
                try:
                    end = dt.date(int(m.group(5)), int(m.group(4)), int(m.group(3)))
                except ValueError:
                    continue
                key = plan.people.key(m.group(2))
                if key not in out or out[key][2] < end:
                    kind = ARRET if norm(m.group(1)).startswith("arret") else CONGE
                    out[key] = (kind, m.group(2).strip(), end, (m.group(6) or "").strip() or None)
    return out


def next_month_path(plan: Planning) -> Path:
    ny, nm, _m = next_month_plan(plan)
    return plan.cfg.dossier / f"plannings {ny}" / f"Planning {MONTHS[nm - 1]} {ny}.ods"


def date_cells(plan: Planning, after: dt.date, end: dt.date):
    """(semaine, jour) des dates après « after » jusqu'à « end », dans ce planning."""
    for w in plan.weeks:
        if w.start:
            days = [d for d in w.day_cols if after < w.date(d) <= end]
            if days:
                yield w, days


def set_arret(plan: Planning, key: str, name: str, after: dt.date, end: dt.date,
              repl: str | None, note: str) -> tuple[int, list[int]]:
    """Arrêt (discret) : pas de case « arrêt ». Semaine entièrement couverte : avec un remplaçant,
    son nom prend la place de celui de la personne (mêmes horaires) ; sinon les jours d'arrêt
    sont vidés, et le remplaçant a sa propre ligne pour ces jours-là. Note sous le tableau."""
    n, weeks = 0, []
    for i in range(len(plan.weeks)):
        w = plan.weeks[i]
        if not w.start:
            continue
        rows = [r for r in w.rows if r.single == key]
        days = [d for d in w.day_cols if after < w.date(d) <= end]
        if not rows or not days:
            continue
        worked = {d for r in rows for d, c in r.cells.items() if c.kind != VIDE}
        full = worked <= set(days)
        keep = (HEURES, RENVOI, REPOS)
        jobs = []
        for r in rows:
            values = {d: r.cells[d].text.strip() for d in days
                      if d in r.cells and r.cells[d].kind in keep}
            if repl and full:
                w.sheet.set(r.r, w.note_col, repl.strip())
                for d in days:
                    if d in r.cells and r.cells[d].kind not in (VIDE, *keep):
                        w.sheet.set(r.r, w.day_cols[d], "", plan.base_style(w, r))
                continue
            for d in days:
                if d in r.cells and r.cells[d].kind != VIDE:
                    w.sheet.set(r.r, w.day_cols[d], "", plan.base_style(w, r))
                    n += 1
            if repl and any(classify(v, plan.rayons).kind in (HEURES, RENVOI) for v in values.values()):
                rayon_rows = [t for t in w.rows if t.rayon == r.rayon]
                same = next((t for t in rayon_rows if norm(t.name) == norm(repl)), None)
                jobs.append((rayon_rows[-1], same, values))
        if repl and full:
            n += len(days)
        for last, same, values in sorted(jobs, key=lambda j: j[0].r, reverse=True):
            if same is not None:  # le remplaçant a déjà sa ligne dans ce rayon
                for d, v in values.items():
                    w.sheet.set(same.r, w.day_cols[d], v, plan.style_for(w, same, classify(v, plan.rayons)))
                continue
            new_r = w.sheet.insert_row_like(last.r, last.r)
            w.sheet.set(new_r, w.note_col, repl.strip())
            for d, col in w.day_cols.items():
                v = values.get(d, "")
                v = v if classify(v, plan.rayons).kind in (HEURES, RENVOI) else ""
                w.sheet.set(new_r, col, v, plan.style_for(w, last, classify(v, plan.rayons)))
            last_col = max(w.day_cols.values())
            for c in range(last_col + 1, last_col + 6):
                if w.sheet.text(new_r, c):
                    w.sheet.set(new_r, c, "")
        plan.reparse()
        w = plan.weeks[i]
        if not on_leave(w, key):  # des congés prévus pendant l'arrêt : le titre n'en parle plus
            title_conges(plan, w, key, name, False)
        add_note(w, note)
        plan.reparse()
        weeks.append(w.number)
    return n, weeks


ARRET_NOTE = re.compile(r"Arrêt : (.+?) du \d{1,2}/\d{1,2} au \d{1,2}/\d{1,2}, remplacée? ?(?:\(e\))? par (.+?)\s*$")


ANY_ARRET = re.compile(r"^Arrêt : .+ du \d{1,2}/\d{1,2} au \d{1,2}/\d{1,2}")


def clone_plan(plan: Planning) -> Planning:
    """Copie en mémoire (modifications non enregistrées comprises)."""
    other = Planning.__new__(Planning)
    other.path, other.cfg, other.year, other.month = plan.path, plan.cfg, plan.year, plan.month
    other.doc = OdsDoc(plan.doc.to_bytes())
    other.reparse()
    return other


def without_arrets(plan: Planning) -> Planning:
    """Copie du planning où les arrêts sont défaits : la ligne passée au remplaçant reprend le nom
    de la personne arrêtée, et les notes d'arrêt / de suite à reporter disparaissent (elles ne
    doivent pas passer dans le mois suivant)."""
    plan = clone_plan(plan)
    for i in range(len(plan.weeks)):
        w = plan.weeks[i]
        lines = w.note_text.split("\n") if w.note_rows else []
        arrets = [m for m in map(ARRET_NOTE.search, lines) if m]
        for m in arrets:
            who, repl = plan.people.key(m.group(1)), norm(m.group(2))
            if any(r.single == who for r in w.rows):
                continue  # semaine entamée : la personne a gardé sa ligne
            for r in w.rows:
                if norm(r.name) == repl:
                    w.sheet.set(r.r, w.note_col, m.group(1).strip())
        kept = [l for l in lines if not ANY_ARRET.search(l) and not PENDING.search(l)]
        if len(kept) != len(lines):
            plan.reparse()
            w = plan.weeks[i]
            set_notes(w, "\n".join(kept))
            plan.reparse()
    return plan


def absence(plan: Planning, kind: str, key: str, name: str, rayon: str | None, start: dt.date,
            end: dt.date, repl: str | None, value: str = "CONGES", first_day=True) -> list[str]:
    """Congés ou arrêt de « start » à « end », remplaçant facultatif. Pour des congés, le premier
    jour est déjà écrit (first_day). Au-delà de ce planning : mois suivant. Renvoie les messages."""
    msgs = []
    last = plan_last_day(plan)
    stop = min(end, last) if last else end
    after = start if (kind == CONGE and first_day) else start - dt.timedelta(days=1)
    if kind == ARRET:
        by = f", remplacé(e) par {repl}" if repl else ", sans remplaçant"
        note = f"Arrêt : {name} du {start:%d/%m} au {end:%d/%m}{by}"
        n, weeks = set_arret(plan, key, name, after, stop, repl, note)
        if weeks:
            what = f"ligne au nom de {repl} / nouvelle ligne {repl}" if repl else "jours d'arrêt vidés"
            msgs.append(f"arrêt noté sous le tableau, semaine{'s' * (len(weeks) > 1)} "
                        f"{', '.join(map(str, weeks))} ({what})")
    else:
        n, weeks = fill_leave(plan, key, rayon, after, stop, value)
        if n:
            msgs.append(f"{value} jusqu'au {DAYS[stop.weekday()].lower()} {stop.day}/{stop.month:02d} : "
                        f"{n} case{'s' * (n > 1)}")
        if repl:
            rw = add_replacement(plan, key, repl, (start, stop))
            msgs.append(f"{repl} remplace {name} en semaine{'s' * (len(rw) > 1)} {', '.join(map(str, rw))}"
                        if rw else f"{repl} a déjà une ligne là où {name} est en congés : rien ajouté")
    if last and end > last:
        msgs.append(absence_beyond(plan, kind, key, name, rayon, end, repl, value))
    return msgs


def absence_beyond(plan: Planning, kind: str, key: str, name: str, rayon: str | None, end: dt.date,
                   repl: str | None, value: str = "CONGES") -> str:
    """Suite d'une absence après la fin de ce planning : écrite dans le mois suivant s'il existe
    (enregistré, avec copie de sécurité), sinon notée sous la dernière semaine pour la création
    du mois (touche n)."""
    last = plan_last_day(plan)
    try:
        nxt = next_month_path(plan)
    except ValueError:
        nxt = None
    if nxt is not None and nxt.exists():
        if is_locked(str(nxt)):
            return f"{nxt.stem} est ouvert dans LibreOffice : la suite (jusqu'au {end:%d/%m}) est à y saisir à la main."
        other = Planning(str(nxt), plan.cfg)
        absence(other, kind, key, name, rayon, last + dt.timedelta(days=1), end, repl, value, first_day=False)
        save(other)
        return f"{nxt.stem} : suite jusqu'au {end:%d/%m} écrite et enregistrée."
    add_note(plan.weeks[-1], pending_note(kind, name, end, repl))
    return (f"Suite jusqu'au {end:%d/%m} notée sous la semaine {plan.weeks[-1].number} : "
            "elle sera reportée à la création du mois suivant (n).")


# ---------------------------------------------------------------------------
# Remplaçants
# ---------------------------------------------------------------------------

def leave_people(plan: Planning) -> dict[str, dict]:
    """Salariés en congé dans le mois : clé → {name, rayons, weeks: {n° semaine: {jours}}}."""
    out: dict[str, dict] = {}
    for w in plan.weeks:
        for row in w.rows:
            k = row.single
            if not k or row.placeholder or plan.people.is_direction(k):
                continue
            days = {d for d, c in row.cells.items() if c.leave}
            if not days:
                continue
            e = out.setdefault(k, {"name": row.name.strip(), "rayons": [], "weeks": {}})
            if row.rayon not in e["rayons"]:
                e["rayons"].append(row.rayon)
            e["weeks"].setdefault(w.number, set()).update(days)
    return out


def days_label(days) -> str:
    """{0,1,2,3,4,5} → « lun→sam » ; {1,3} → « mar, jeu »."""
    days = sorted(days)
    parts, i = [], 0
    while i < len(days):
        j = i
        while j + 1 < len(days) and days[j + 1] == days[j] + 1:
            j += 1
        a, b = DAYS_SHORT[days[i]].lower(), DAYS_SHORT[days[j]].lower()
        parts.append(a if i == j else f"{a}, {b}" if j == i + 1 else f"{a}→{b}")
        i = j + 1
    return ", ".join(parts)


def add_replacement(plan: Planning, target: str, name: str,
                    dates: tuple[dt.date, dt.date] | None = None) -> list[int]:
    """Ajoute « name » à la place de « target » : dans chaque semaine où target a des congés,
    une ligne en bas de chacun de ses rayons, avec ses horaires habituels les jours de congé
    (renvois compris). Renvoie les numéros des semaines touchées."""
    done = []
    for i in range(len(plan.weeks)):
        w = plan.weeks[i]
        rows = [r for r in w.rows if r.single == target]
        off = {d for r in rows for d, c in r.cells.items() if c.leave
               and (dates is None or (w.start and dates[0] <= w.date(d) <= dates[1]))}
        if not off:
            continue
        usual = usual_cells(plan, w)
        jobs = []
        for r in rows:
            rayon_rows = [t for t in w.rows if t.rayon == r.rayon]
            if any(norm(t.name) == norm(name) for t in rayon_rows):
                continue
            values = {d: usual.get((r.r, d), "") for d in sorted(off)}
            values = {d: v for d, v in values.items() if classify(v, plan.rayons).kind in (HEURES, RENVOI)}
            jobs.append((rayon_rows[-1], values))
        for last, values in sorted(jobs, key=lambda j: j[0].r, reverse=True):
            new_r = w.sheet.insert_row_like(last.r, last.r)
            w.sheet.set(new_r, w.note_col, name.strip())
            for d, col in w.day_cols.items():
                v = values.get(d, "")
                w.sheet.set(new_r, col, v, plan.style_for(w, last, classify(v, plan.rayons)))
            last_col = max(w.day_cols.values())
            for c in range(last_col + 1, last_col + 6):
                if w.sheet.text(new_r, c):
                    w.sheet.set(new_r, c, "")
        if jobs:
            done.append(w.number)
            plan.reparse()
    return done


def rename_row(plan: Planning, week: Week, row: Row, new: str, all_weeks: bool) -> int:
    """Renomme la ligne (cette semaine, ou la même ligne dans toutes les semaines)."""
    ident = row_ident(row)
    idx = [r for r in week.rows if row_ident(r) == ident].index(row)
    n = 0
    for w in (plan.weeks if all_weeks else [week]):
        same = [r for r in w.rows if row_ident(r) == ident]
        if len(same) > idx:
            w.sheet.set(same[idx].r, w.note_col, new.strip())
            n += 1
    plan.reparse()
    return n


# ---------------------------------------------------------------------------
# Paquets cadeaux
# ---------------------------------------------------------------------------

# fonds des stands dans le tableur (palette claire de LibreOffice), sauf couleurs déjà prises
PAQUETS_COLORS = ["#ffa6a6", "#ffe994", "#b4c7dc", "#afd095", "#ffd8ce", "#e0c2cd"]


def is_paquets(cfg: Config, rayon: str | None) -> bool:
    return bool(rayon) and norm(rayon) in {norm(r) for r in cfg.paquets_rayons}


def paquets_period(cfg: Config, week: Week) -> bool:
    """La semaine (lundi→samedi) touche la période des paquets cadeaux (réglage [paquets])."""
    if not week.start or not cfg.paquets_stands:
        return False
    (d1, m1), (d2, m2) = cfg.paquets_du, cfg.paquets_au
    sat = week.start + dt.timedelta(days=5)
    for y in (week.start.year - 1, week.start.year):
        try:
            a, b = dt.date(y, m1, d1), dt.date(y + (m2 < m1), m2, d2)
        except ValueError:
            continue
        if week.start <= b and sat >= a:
            return True
    return False


def add_paquets(plan: Planning, week: Week, names: dict[str, list[str]] | None = None) -> list[str]:
    """Ajoute en bas du tableau les stands de paquets cadeaux qui manquent à la semaine : un rayon
    par stand (cellule fusionnée, fond à lui), lignes « à pourvoir » ou noms donnés."""
    cfg, doc, sh = plan.cfg, plan.doc, week.sheet
    have = {norm(n) for n, *_x in week.rayon_spans}
    missing = [r for r in cfg.paquets_rayons if norm(r) not in have]
    if not missing or not week.rows:
        return []
    last = week.rows[-1]
    name_col = week.note_col
    rayon_col = max(0, name_col - 1)
    span = next((sp for sp in week.rayon_spans if sp[0] == last.rayon), None)
    label_style = span[3] if span else last.name_style
    after = last.r
    if span:
        after = max(after, span[1] + sh.row_span(span[1], rayon_col) - 1)
    day_style = plan.base_style(week, last)
    used = {(c or "").lower() for c in plan.rayon_colors.values()}
    colors = [c for c in PAQUETS_COLORS if c not in used] or PAQUETS_COLORS
    last_col = max(week.day_cols.values())
    for i, rayon in enumerate(cfg.paquets_rayons):
        if rayon not in missing:
            continue
        color = colors[i % len(colors)]
        people = list((names or {}).get(rayon, []))
        first = None
        for k in range(max(cfg.paquets_lignes, len(people))):
            new_r = sh.insert_row_plain(last.r, after)
            first = new_r if first is None else first
            after = new_r
            if k == 0:
                sh.set(new_r, rayon_col, rayon, doc.recolored_style(label_style, color))
            else:
                sh.set(new_r, rayon_col, "")
            sh.set(new_r, name_col, people[k] if k < len(people) else PLACEHOLDER,
                   doc.recolored_style(last.name_style, color))
            for col in week.day_cols.values():
                sh.set(new_r, col, "", doc.recolored_style(day_style, color))
            for c in range(last_col + 1, last_col + 6):
                if sh.text(new_r, c):
                    sh.set(new_r, c, "")
        sh.merge_down(first, rayon_col, after - first + 1)
    plan.reparse()
    return missing


# ---------------------------------------------------------------------------
# Personnes
# ---------------------------------------------------------------------------

def add_person(plan: Planning, week: Week, rayon: str, name: str, all_weeks=True) -> int:
    """Ajoute une ligne « name » en fin de rayon (dans chaque semaine si all_weeks)."""
    targets = plan.weeks if all_weeks else [week]
    added = 0
    for w in targets:
        rows = [r for r in w.rows if r.rayon == rayon]
        if not rows:
            continue
        last = rows[-1]
        new_r = w.sheet.insert_row_like(last.r, last.r)
        w.sheet.set(new_r, w.day_cols[0] - 1, name.strip())
        base = plan.base_style(w, last)
        for d, c in w.day_cols.items():
            w.sheet.set(new_r, c, "", base)
        # notes à droite des jours : on ne recopie pas celles de la ligne modèle
        last_col = max(w.day_cols.values())
        for c in range(last_col + 1, last_col + 6):
            if w.sheet.text(new_r, c):
                w.sheet.set(new_r, c, "")
        added += 1
    plan.reparse()
    return added


def delete_row(plan: Planning, week: Week, row: Row):
    rows = [r for r in week.rows if r.rayon == row.rayon]
    if len(rows) <= 1:
        raise ValueError("C'est la dernière ligne du rayon : vide plutôt ses cellules.")
    week.sheet.delete_row(row.r)
    plan.reparse()


# ---------------------------------------------------------------------------
# Enregistrement
# ---------------------------------------------------------------------------

def backup(path: str, keep=40):
    p = Path(path)
    if not p.exists():
        return None
    d = STATE_DIR / "backups" / p.stem
    d.mkdir(parents=True, exist_ok=True)
    dest = d / f"{p.stem} {time.strftime('%Y-%m-%d %H%M%S')}.ods"
    shutil.copy2(p, dest)
    olds = sorted(d.glob("*.ods"))
    for old in olds[:-keep]:
        old.unlink(missing_ok=True)
    return dest


def save(plan: Planning, path: str | None = None):
    path = path or plan.path
    if is_locked(path):
        raise Locked(path)
    backup(path)
    data = plan.doc.to_bytes()
    tmp = Path(path).with_name(f".{Path(path).name}.planning-tmp")
    tmp.write_bytes(data)
    if Path(path).exists():
        shutil.copymode(path, tmp)
    os.replace(tmp, path)


def publish(src: str, dest_dir: str) -> Path:
    """Recopie le planning « src » dans le dossier de publication (partagé, lu par les postes
    salariés). Écriture atomique : fichier temporaire dans le dossier de destination puis
    remplacement, pour qu'un salarié ne tombe jamais sur un fichier à moitié copié. Lève une
    OSError si le dossier est injoignable (serveur du magasin éteint, hors réseau local)."""
    dest_dir = Path(dest_dir)
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / Path(src).name
    tmp = dest.with_name(f".{dest.name}.planning-tmp")
    shutil.copyfile(src, tmp)
    try:
        shutil.copystat(src, tmp)   # date du fichier ; refusé par certains partages réseau (gvfs)
    except OSError:
        pass
    os.replace(tmp, dest)
    return dest


def sync_command() -> list[str] | None:
    """Commande qui synchronise tout de suite le dossier des plannings avec le Drive, ou None
    si ce poste n'a pas la synchro. L'appli ne parle jamais au Drive : elle relance la synchro
    déjà installée (Omarchy : service goulard-sync ; Windows : script du paquet direction),
    qui attend la fin d'une synchro déjà en cours plutôt que de rendre la main tout de suite."""
    if os.name == "nt":
        script = Path(os.environ.get("LOCALAPPDATA", "")) / "PlanningGoulard" / "synchro" / "goulard-sync.ps1"
        if not script.is_file():
            return None
        ps = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
        return [str(ps), "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script), "-Attendre"]
    if shutil.which("systemctl"):
        r = subprocess.run(["systemctl", "--user", "cat", "goulard-sync.service"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if r.returncode == 0:
            return ["systemctl", "--user", "start", "goulard-sync.service"]  # attend la fin du service
    return None


def sync_blocked() -> list[str]:
    """Plannings dont la synchro a refusé la suppression (garde-fou de goulard-sync) : la
    synchro n'est plus faite tant qu'ils ne sont pas restaurés ou la suppression autorisée."""
    if os.name == "nt":
        f = Path(os.environ.get("LOCALAPPDATA", "")) / "PlanningGoulard" / "synchro" / "suppression-bloquee.txt"
    else:
        f = Path.home() / ".local" / "state" / "goulard-sync.bloque"
    try:
        lines = f.read_text(encoding="utf-8-sig").splitlines()
    except OSError:
        return []
    return [Path(l.strip().replace("\\", "/")).stem for l in lines if l.strip()]


def run_sync(cmd: list[str], timeout: int = 300) -> tuple[bool, str]:
    """Lance la synchro et attend sa fin : (réussie, détail en cas d'échec)."""
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0  # pas de console par-dessus l'appli
    try:
        r = subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True, text=True,
                           errors="replace", timeout=timeout, creationflags=flags)
    except subprocess.TimeoutExpired:
        return False, f"pas terminée après {timeout // 60} minutes"
    except OSError as e:
        return False, str(e)
    if r.returncode == 0:
        return True, ""
    lines = (r.stderr or r.stdout).strip().splitlines()
    return False, lines[-1] if lines else f"code {r.returncode}"


# ---------------------------------------------------------------------------
# Mois suivant
# ---------------------------------------------------------------------------

def next_month_plan(plan: Planning):
    """(année, mois, [lundis]) du mois qui suit le fichier courant."""
    year, month = plan.year, plan.month
    if not year or not month:
        raise ValueError("Nom de fichier non reconnu (attendu « Planning <mois> <année>.ods »)")
    ny, nm = (year + 1, 1) if month == 12 else (year, month + 1)
    starts = [w.start for w in plan.weeks if w.start]
    if starts:
        monday = max(starts) + dt.timedelta(days=7)
    else:
        first = dt.date(ny, nm, 1)
        monday = first - dt.timedelta(days=first.weekday())
    last_day = (dt.date(ny + (nm == 12), nm % 12 + 1, 1) - dt.timedelta(days=1))
    mondays = []
    while monday <= last_day:
        mondays.append(monday)
        monday += dt.timedelta(days=7)
    return ny, nm, mondays


def is_routine(cell, cfg: Config) -> bool:
    """Case reprise telle quelle dans un planning type : horaire, repos, renvoi ou vide —
    pas un congé, une réunion, une vente ext. ni une COM."""
    if cell.kind in (VIDE, REPOS, RENVOI):
        return True
    if cell.kind != HEURES:
        return False
    n = norm(cell.text)
    return not any(n.startswith(k) for k in (*cfg.variables, *cfg.complement))


def routine_text(row: Row, day: int, cfg: Config) -> str:
    """Valeur d'une case reprise dans un nouveau mois : vide si congé, réunion, vente ext., COM."""
    c = row.cells.get(day)
    return c.text.strip() if c is not None and is_routine(c, cfg) else ""


def usual_cells(plan: Planning, template: Week) -> dict[tuple[int, int], str]:
    """(ligne de la semaine modèle, jour) → valeur habituelle de la ligne ce jour-là dans le mois.

    Par personne, une vraie semaine entière (les roulements, ex. un samedi sur deux, restent
    cohérents) : celle qui revient le plus souvent parmi ses semaines sans congé ni événement,
    à égalité la plus proche de ses habitudes case par case, puis la semaine de base, la plus récente. Sans semaine « propre » : case par case,
    la valeur la plus fréquente des cases routine. Rien de connu : case vidée."""
    from collections import Counter
    cfg = plan.cfg

    def ident(row):
        return row.rayon, norm(row.name)

    def text(row, d):
        c = row.cells.get(d)
        return c.text.strip() if c else ""

    out = {}
    # case par case
    for row in template.rows:
        for d in template.day_cols:
            counts, texts = Counter(), {}
            for w in plan.weeks:
                for rw in w.rows:
                    c = rw.cells.get(d)
                    if ident(rw) == ident(row) and (c is None or is_routine(c, cfg)):
                        counts[norm(text(rw, d))] += 1
                        texts.setdefault(norm(text(rw, d)), text(rw, d))
            if not counts:
                out[row.r, d] = ""
                continue
            best = max(counts.values())
            top = [k for k, n in counts.items() if n == best]
            mine = [k for k in top if k == norm(text(row, d))]
            out[row.r, d] = texts[(mine or top)[0]]

    # semaine entière, par personne
    keys = {row.single for row in template.rows if row.single}
    for key in keys:
        rows = [r for r in template.rows if r.single == key]
        clean = []   # (semaine, {ident: ligne})
        for w in plan.weeks:
            mine = {ident(r): r for r in w.rows if r.single == key}
            if mine and all(is_routine(c, cfg) for r in mine.values() for c in r.cells.values()):
                clean.append((w, mine))
        if not clean:
            continue

        def pattern(mine):
            return tuple(norm(text(mine[ident(r)], d)) if ident(r) in mine else None
                         for r in rows for d in template.day_cols)

        freq = Counter(pattern(m) for _w, m in clean)
        habit = tuple(norm(out[r.r, d]) for r in rows for d in template.day_cols)

        def score(im):
            i, (w, mine) = im
            pat = pattern(mine)
            return (freq[pat], sum(a == b for a, b in zip(pat, habit)), w is template, i)

        w, mine = max(enumerate(clean), key=score)[1]
        for r in rows:
            if ident(r) in mine:
                for d in template.day_cols:
                    out[r.r, d] = text(mine[ident(r)], d)
    return out


def com_days(plan: Planning, template: Week, usual) -> dict[tuple[int, int], str]:
    """(ligne, jour) → texte des journées COM fixes (réglage [com]), ex. « COM 10h-18h » : sur la
    ligne où la personne travaille habituellement ce jour-là, avec ses horaires habituels de ce
    jour (l'horaire du réglage ne sert que si elle n'en a pas)."""
    out = {}
    for name, (d, hours) in plan.cfg.com.items():
        key = plan.people.key(name)
        rows = [r for r in template.rows if r.single == key and d in template.day_cols]
        worked = [r for r in rows if classify(usual.get((r.r, d), ""), plan.rayons).kind == HEURES]
        if worked:
            hours = usual[worked[0].r, d]
        if worked or rows:
            out[(worked or rows)[0].r, d] = normalize_input(f"COM {hours}".strip(), plan.rayons)
    return out


def absents(plan: Planning, week: Week) -> set[str]:
    """Salariés (hors direction) en congé au moins un jour de la semaine."""
    return {k for row in week.rows for k in row.keys
            if not plan.people.is_direction(k) and any(c.kind == CONGES for c in row.cells.values())}


def base_week(plan: Planning) -> Week:
    """Semaine qui donne les lignes du planning type : la moins touchée par les congés,
    à égalité la plus récente."""
    def keys(w):
        return {r.single for r in w.rows if r.single and not r.placeholder
                and not plan.people.is_direction(r.single) and not is_paquets(plan.cfg, r.rayon)}

    seen = Counter(k for w in plan.weeks for k in keys(w))
    regulars = {k for k, n in seen.items() if 2 * n > len(plan.weeks)}
    # un habitué absent de la semaine (arrêt : son remplaçant a pris sa ligne) compte comme un congé
    return min(reversed(plan.weeks), key=lambda w: len(absents(plan, w)) + len(regulars - keys(w)))


def replacement_rows(plan: Planning, base: Week) -> list[Row]:
    """Lignes de remplacement de la semaine de base, absentes du planning type : présentes au plus
    une semaine sur deux, ou seulement les semaines où un collègue du rayon est en congé."""
    out = []
    for row in base.rows:
        if not row.single or plan.people.is_direction(row.single) or is_paquets(plan.cfg, row.rayon):
            continue  # stands de paquets cadeaux : retirés à part, remis selon la période
        ident = row.rayon, norm(row.name)
        seen = [w for w in plan.weeks if any((r.rayon, norm(r.name)) == ident for r in w.rows)]
        covering = all(any(r.rayon == row.rayon and r.single != row.single
                           and any(c.kind == CONGES for c in r.cells.values()) for r in w.rows)
                       for w in seen)
        if 2 * len(seen) <= len(plan.weeks) or (len(seen) < len(plan.weeks) and covering):
            out.append(row)
    # jamais un rayon entier
    for rayon in {r.rayon for r in out}:
        if all(r in out for r in base.rows if r.rayon == rayon):
            out = [r for r in out if r.rayon != rayon]
    return out


def direction_rows(plan: Planning, base: Week) -> list[Row]:
    """Lignes de la direction : pas reprises dans un nouveau mois (elle s'ajoute au besoin, touche A),
    sauf si le rayon n'aurait plus aucune ligne."""
    rows = [r for r in base.rows if r.keys and all(plan.people.is_direction(k) for k in r.keys)]
    return [r for r in rows if any(o.rayon == r.rayon and o not in rows for o in base.rows)]


def row_ident(row: Row) -> tuple[str | None, str]:
    return row.rayon, norm(row.name)


def ending_replacements(plan: Planning) -> dict[str, list[Row]]:
    """Remplaçants encore présents la dernière semaine du mois, que le planning type ne reprend
    pas : personne → ses lignes de la dernière semaine (à reconduire ou non, au choix)."""
    base = base_week(plan)
    gone = {row_ident(r) for r in replacement_rows(plan, base)}
    kept = {row_ident(r) for r in base.rows} - gone
    out: dict[str, list[Row]] = {}
    following = {plan.people.key(repl) for _k, _n, _e, repl in pending_leave(plan).values() if repl}
    for row in plan.weeks[-1].rows:
        if row.single in following:
            continue  # remplaçant d'une absence qui continue : reporté avec elle
        if (not row.single or plan.people.is_direction(row.single) or row_ident(row) in kept
                or is_paquets(plan.cfg, row.rayon) or row.placeholder):
            continue
        out.setdefault(row.single, []).append(row)
    # au moins un horaire cette semaine-là : sinon rien à reconduire
    return {k: rows for k, rows in out.items()
            if any(c.kind == HEURES for r in rows for c in r.cells.values())}


def regular_person(plan: Planning, name: str) -> tuple[str, str] | None:
    """(clé, nom) d'un salarié du planning type à partir d'un prénom tapé (surnoms compris)."""
    key = plan.people.key(name)
    for row in base_week(plan).rows:
        if row.single == key and not plan.people.is_direction(key):
            return key, row.name.strip()
    return None


def create_next_month(plan: Planning, cfg: Config, keep: dict[str, str | None] | None = None
                      ) -> tuple[str, list[str], list[str]]:
    """Crée le mois suivant sur une semaine type. Renvoie (fichier, remplaçants retirés, autres
    informations : stands de paquets cadeaux, congés reportés).

    keep : remplaçants reconduits, clé de personne → None (mêmes lignes et horaires que la dernière
    semaine) ou clé de la personne qu'il remplace (ses lignes et horaires habituels ; elle passe
    en congés tout le mois)."""
    keep = dict(keep or {})
    pending = pending_leave(plan)
    plan = without_arrets(plan)
    template = base_week(plan)
    last = plan.weeks[-1]
    ending = ending_replacements(plan)
    carried = [r for k, target in keep.items() if target is None for r in ending.get(k, [])]
    carried_ids = {row_ident(r) for r in carried}
    removed = [r for r in replacement_rows(plan, template) if row_ident(r) not in carried_ids]
    paquets = [r for r in template.rows if is_paquets(cfg, r.rayon)]
    dropped = list({r.r: r for r in removed + direction_rows(plan, template) + paquets}.values())
    in_base = {row_ident(r) for r in template.rows}
    usual = usual_cells(plan, template)
    # lignes ajoutées en bas d'un rayon : (dernière ligne du rayon, nom, valeurs par jour)
    inserts = []
    for r in carried:
        rayon_rows = [t for t in template.rows if t.rayon == r.rayon]
        if row_ident(r) not in in_base and rayon_rows:
            inserts.append((rayon_rows[-1], r.name.strip(),
                            {d: routine_text(r, d, cfg) for d in template.day_cols}))
    replaced = {}   # clé → nom des personnes remplacées : en congés tout le mois
    for k, target in keep.items():
        if target is None or not ending.get(k):
            continue
        name = ending[k][0].name.strip()
        for row in (r for r in template.rows if r.single == target):
            replaced[target] = row.name.strip()
            rayon_rows = [t for t in template.rows if t.rayon == row.rayon]
            inserts.append((rayon_rows[-1], name, {d: usual.get((row.r, d), "") for d in template.day_cols}))
    ny, nm, mondays = next_month_plan(plan)
    folder = cfg.dossier / f"plannings {ny}"
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / f"Planning {MONTHS[nm - 1]} {ny}.ods"
    if dest.exists():
        raise FileExistsError(str(dest))

    doc = OdsDoc(plan.doc.to_bytes())
    ss = doc.spreadsheet
    tables = ss.findall(q("table", "table"))
    week_tables = [t for t in tables if re.match(r"^\s*semaine[\s_-]*\d+\s*$", t.get(q("table", "name")), re.I)]
    tpl = next(t for t in week_tables if t.get(q("table", "name")) == template.sheet.name)
    anchor = week_tables[0]
    import copy
    new_tables = []
    for i, monday in enumerate(mondays, 1):
        t = copy.deepcopy(tpl)
        t.set(q("table", "name"), f"Semaine_{i}")
        anchor.addprevious(t)
        new_tables.append(t)
    for t in week_tables:
        ss.remove(t)

    # planning type : horaires habituels de chaque salarié, sans congés ni événements
    last_rows = {row_ident(r): r for r in last.rows}
    for row in template.rows:
        if row_ident(row) in carried_ids:
            for d in template.day_cols:
                usual[row.r, d] = routine_text(last_rows[row_ident(row)], d, cfg)
    com_rows = com_days(plan, template, usual)
    for row in template.rows:
        if row.single in replaced:
            for d in template.day_cols:
                if usual.get((row.r, d)):
                    usual[row.r, d] = "CONGES"
            com_rows = {k: v for k, v in com_rows.items() if k[0] != row.r}
    for i, (t, monday) in enumerate(zip(new_tables, mondays)):
        sh = Sheet(doc, t)
        sh.set(template.title_r, 0, title_for(monday, list(replaced.values())))
        for row in template.rows:
            direction = all(plan.people.is_direction(k) for k in row.keys)
            for d, col in template.day_cols.items():
                c = row.cells.get(d) or classify("", plan.rayons)
                if direction:
                    if c.kind == CONGES:
                        sh.set(row.r, col, "", plan.base_style(template, row))
                    continue
                want = com_rows[row.r, d] if i == 0 and (row.r, d) in com_rows else usual.get((row.r, d), c.text)
                if norm(want) != norm(c.text):
                    sh.set(row.r, col, want, plan.style_for(template, row, classify(want, plan.rayons)))
        changes = [(row.r, "del", row, None) for row in dropped] + \
              [(anchor_row.r + 0.5, "ins", anchor_row, (name, values)) for anchor_row, name, values in inserts]
        for _k, what, row, src in sorted(changes, key=lambda o: o[0], reverse=True):
            if what == "del":
                sh.delete_row(row.r)
                continue
            name, values = src
            new_r = sh.insert_row_like(row.r, row.r)
            sh.set(new_r, template.day_cols[0] - 1, name)
            for d, col in template.day_cols.items():
                value = values.get(d, "")
                sh.set(new_r, col, value, plan.style_for(template, row, classify(value, plan.rayons)))
            last_col = max(template.day_cols.values())
            for c in range(last_col + 1, last_col + 6):
                if sh.text(new_r, c):
                    sh.set(new_r, c, "")

    settings = doc.entry("settings.xml")
    if settings:
        settings = re.sub(rb'(config:name="ActiveTable" config:type="string">)[^<]*(<)',
                          rb"\1Semaine_1\2", settings)
        doc.replace_entry("settings.xml", settings)
    data = doc.to_bytes()
    Path(dest).write_bytes(data)

    # 2e passage sur le fichier créé : stands de paquets cadeaux, congés qui continuent
    info = []
    new = Planning(str(dest), cfg)
    names = {}   # les personnes des stands en fin de mois restent (sans leurs horaires)
    for row in last.rows:
        if is_paquets(cfg, row.rayon) and not row.placeholder:
            names.setdefault(row.rayon, []).append(row.name.strip())
    weeks = []
    for i in range(len(new.weeks)):
        if paquets_period(cfg, new.weeks[i]) and add_paquets(new, new.weeks[i], names):
            weeks.append(str(new.weeks[i].number))
    if weeks:
        info.append(f"stands de paquets cadeaux ({', '.join(cfg.paquets_stands)}) en semaine"
                    f"{'s' * (len(weeks) > 1)} {', '.join(weeks)}")
    first = min((w.start for w in new.weeks if w.start), default=None)
    for key, (kind, name, end, repl) in pending.items() if first else ():
        if end >= first and absence(new, kind, key, name, None, first, end, repl, first_day=False):
            info.append(f"{'arrêt' if kind == ARRET else 'congés'} de {name} jusqu'au {end:%d/%m}"
                        + (f" (remplacé(e) par {repl})" if repl else ""))
    if info:
        Path(dest).write_bytes(new.doc.to_bytes())
    return str(dest), [f"{r.name} ({r.rayon})" for r in removed], info


def find_plannings(cfg: Config) -> list[str]:
    files = []
    for p in cfg.dossier.rglob("*.ods"):
        if p.name.startswith(".") or not p.name.lower().startswith("planning"):
            continue
        y, m = month_of_filename(str(p))
        if y and m:
            files.append((y, m, str(p)))
    files.sort(reverse=True)
    return [f for *_k, f in files]


def default_planning(cfg: Config, today: dt.date | None = None) -> str | None:
    """Le planning qui contient la semaine en cours (ex. le 1er décembre : souvent encore dans
    celui de novembre), sinon celui du mois, sinon le plus récent."""
    files = find_plannings(cfg)
    today = today or dt.date.today()
    prev = today.replace(day=1) - dt.timedelta(days=1)
    by_month = {month_of_filename(f): f for f in reversed(files)}
    candidates = [by_month.get(ym) for ym in ((today.year, today.month), (prev.year, prev.month))]
    for f in filter(None, candidates):
        try:
            plan = Planning(f, cfg)
        except Exception:
            continue
        if any(w.start and w.start <= today <= w.start + dt.timedelta(days=6) for w in plan.weeks):
            return f
    return candidates[0] or (files[0] if files else None)


# ---------------------------------------------------------------------------
# Prénoms connus (complétion des fenêtres qui demandent un nom)
# ---------------------------------------------------------------------------

_FILE_CACHE: dict[str, tuple[float, Counter, dict]] = {}


def plan_names(plan: Planning) -> Counter:
    """Les prénoms des lignes du planning (alias résolus : Prénom → Prénom), avec leur nombre
    d'apparitions. Pas les « Prénom/Prénom », « Pause », « à pourvoir » ni les renvois de rayon."""
    names: Counter = Counter()
    for w in plan.weeks:
        for r in w.rows:
            n = r.name.strip()
            if (not n or r.placeholder or re.search(r"[/&+\d]", n) or norm(n).startswith("pause")
                    or plan.rayons.resolve(n)):
                continue
            names[plan.people.canonical(n)] += 1
    return names


def scan_files(cfg: Config, files: list[str]) -> tuple[Counter, dict]:
    """Prénoms et absences de plusieurs plannings (fichiers relus seulement s'ils ont changé)."""
    total: Counter = Counter()
    absences: dict[str, dict[str, dict[dt.date, str]]] = {}
    for f in files:
        try:
            mtime = os.path.getmtime(f)
            if f not in _FILE_CACHE or _FILE_CACHE[f][0] != mtime:
                plan = Planning(f, cfg)
                _FILE_CACHE[f] = (mtime, plan_names(plan), month_absences(plan))
        except Exception:
            continue
        total += _FILE_CACHE[f][1]
        merge_absences(absences, _FILE_CACHE[f][2])
    return total, absences


def merge_absences(into: dict, more: dict) -> dict:
    for key, kinds in more.items():
        for kind, dates in kinds.items():
            into.setdefault(key, {}).setdefault(kind, {}).update(dates)
    return into


def cumul_start(cfg: Config, plan: Planning) -> dt.date | None:
    """Début du cumul des congés (réglage cumul_conges_depuis, 1/01 par défaut) avant ce planning."""
    first = min((w.start for w in plan.weeks if w.start), default=None)
    if not first:
        return None
    day, month = cfg.cumul_depuis
    start = dt.date(first.year, month, day)
    return start if start <= first + dt.timedelta(days=6) else dt.date(first.year - 1, month, day)


def complete_name(typed: str, names: Counter, exact=False) -> str | None:
    """« jean » → « Prénom », « aqui » → « Prénom » : le prénom connu qui commence par ce qui
    est tapé (sans tenir compte des majuscules, des accents ni des tirets), le plus fréquent d'abord.
    exact : un prénom tapé en entier renvoie son écriture habituelle."""
    def loose(n):  # « jean pi » ou « jean-pi » → Prénom
        return re.sub(r"\s*-\s*|\s+", " ", norm(n))

    t = loose(typed)
    if not t:
        return None
    spellings: dict[str, Counter] = {}
    for n, c in names.items():
        spellings.setdefault(loose(n), Counter())[n] += c
    if exact:  # tapé en entier : la bonne écriture (« jean pierre » → Prénom), sinon rien
        return max(spellings[t].items(), key=lambda nc: (nc[0].lower() != norm(nc[0]), nc[1]))[0] \
            if t in spellings else None
    hits = [(sum(s.values()), k) for k, s in spellings.items() if k.startswith(t) and k != t]
    if not hits:
        return None
    _c, key = max(hits, key=lambda h: (h[0], -len(h[1])))
    # l'écriture accentuée gagne (Prénom plutôt qu'Prénom), puis la plus fréquente
    return max(spellings[key].items(), key=lambda nc: (nc[0].lower() != norm(nc[0]), nc[1]))[0]


# ---------------------------------------------------------------------------
# Absences du mois (récap)
# ---------------------------------------------------------------------------

# colonnes du récap : clé → titre
ABSENCE_KINDS = {"conges": "Congés", "arret": "Arrêt", "autre": "Autres"}
ARRET_RANGE = re.compile(r"^Arrêt : (.+?) du (\d{1,2})/(\d{1,2}) au (\d{1,2})/(\d{1,2})")


def absence_kind(cell, cfg: Config) -> str | None:
    n = norm(cell.text)
    if cell.kind == CONGES:
        if n.startswith(("ferie", "ferme")):
            return None  # jour du magasin, pas une absence de la personne
        return "arret" if n.startswith(("maladie", "arret")) else "conges"
    if cell.kind in (HEURES, AUTRE):
        if any(n.startswith(v) for v in cfg.variables) or n in cfg.complement \
                or n.split(" ")[0] in cfg.complement:
            return None  # réunion, vente extérieure, COM : du travail, pas une absence
        if cell.kind == AUTRE and not n.startswith("pause") and not re.search(r"\d", n):
            return "autre"  # formation… (pas une note ni un horaire mal tapé)
    return None


def month_absences(plan: Planning) -> dict[str, dict[str, dict[dt.date, str]]]:
    """{personne: {type: {date: texte de la case}}} sur les semaines du planning. Les arrêts
    (rien d'écrit dans la grille) viennent des notes « Arrêt : X du … au … » sous les tableaux."""
    out: dict[str, dict[str, dict[dt.date, str]]] = {}
    for w in plan.weeks:
        for row in w.rows:
            if row.placeholder or norm(row.name).startswith("pause"):
                continue
            for name, key in zip(row.persons, row.keys):
                if plan.people.is_direction(key):
                    continue
                for d, c in row.cells.items():
                    date = w.date(d)
                    kind = absence_kind(c, plan.cfg)
                    if date and kind and not (kind == "autre" and any(
                            r is not row and key in r.keys and d in r.cells and r.cells[d].kind == HEURES
                            for r in w.rows)):
                        out.setdefault(key, {}).setdefault(kind, {})[date] = c.text.strip()
        for _r, line in w.note_rows:
            m = ARRET_RANGE.match(line.strip())
            if not m or not w.start:
                continue
            key = plan.people.key(m.group(1))
            year = w.start.year
            try:
                a = dt.date(year, int(m.group(3)), int(m.group(2)))
                b = dt.date(year, int(m.group(5)), int(m.group(4)))
            except ValueError:
                continue
            if b < a:
                b = b.replace(year=year + 1)
            for d in range(6):  # lundi → samedi de cette semaine
                date = w.start + dt.timedelta(days=d)
                if a <= date <= b:
                    out.setdefault(key, {}).setdefault("arret", {})[date] = "arrêt"
    return out


def date_ranges(dates) -> str:
    """[12/10, 13/10, 14/10, 17/10] → « lun 12/10 → mer 14/10, sam 17/10 » (jours ouvrés suivis)."""
    dates = sorted(dates)
    parts, i = [], 0
    while i < len(dates):
        j = i
        while j + 1 < len(dates) and (dates[j + 1] - dates[j]).days <= (2 if dates[j].weekday() == 5 else 1):
            j += 1
        fmt = lambda x: f"{DAYS_SHORT[x.weekday()].lower()} {x.day}/{x.month:02d}"
        parts.append(fmt(dates[i]) if i == j else f"{fmt(dates[i])} → {fmt(dates[j])}")
        i = j + 1
    return ", ".join(parts)
