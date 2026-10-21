"""Interprétation des feuilles « Semaine_N » selon les habitudes du magasin."""

from __future__ import annotations

import datetime as dt
import os
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from .config import Config
from .ods import OdsDoc, Sheet

DAYS = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]
DAYS_SHORT = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
MONTHS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
          "août", "septembre", "octobre", "novembre", "décembre"]

WEEK_SHEET = re.compile(r"^\s*semaine[\s_-]*(\d+)\s*$", re.I)
HOURS = re.compile(
    r"(?<!\d)(\d{1,2})\s*(?:[hH:]\s*(\d{2})?)?\s*[-–—]\s*(\d{1,2})\s*(?:[hH:]\s*(\d{2})?)?(?!\d)"
)
TITLE_DATES = re.compile(r"du\s+(\d{1,2})\s*/\s*(\d{1,2})\s+au\s+(\d{1,2})\s*/\s*(\d{1,2})", re.I)


def norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def fmt_minutes(m: int) -> str:
    h, mn = divmod(int(m), 60)
    return f"{h}h{mn:02d}" if mn else f"{h}h"


def fmt_range(a: int, b: int) -> str:
    return f"{fmt_minutes(a)}-{fmt_minutes(b)}"


# ---------------------------------------------------------------------------
# Cellule
# ---------------------------------------------------------------------------

VIDE, HEURES, REPOS, CONGES, RENVOI, AUTRE = "vide", "heures", "repos", "conges", "renvoi", "autre"

# nom des lignes vides d'un stand de paquets cadeaux, en attendant la personne embauchée
PLACEHOLDER = "à pourvoir"


@dataclass
class Cell:
    text: str
    kind: str = VIDE
    start: int = 0          # minutes depuis minuit
    end: int = 0
    rayon: str | None = None  # rayon visé pour un renvoi
    style: str | None = None

    @property
    def span(self) -> int:
        return self.end - self.start if self.kind == HEURES else 0

    @property
    def leave(self) -> bool:
        """Congé, maladie… de la personne — pas un jour férié ni une fermeture du magasin."""
        return self.kind == CONGES and not norm(self.text).startswith(("ferie", "ferme"))


def parse_hours(text: str):
    m = HOURS.search(text or "")
    if not m:
        return None
    h1, m1, h2, m2 = m.groups()
    a = int(h1) * 60 + int(m1 or 0)
    b = int(h2) * 60 + int(m2 or 0)
    if not (0 <= a < b <= 24 * 60):
        return None
    return a, b


# ---------------------------------------------------------------------------
# Rayons
# ---------------------------------------------------------------------------

class Rayons:
    """Connaît les rayons et sait relier une abréviation (« BA ») à un rayon."""

    def __init__(self, names: list[str], cfg: Config):
        self.names = names
        self.cfg = cfg
        self.learned: Counter = Counter()

    def initials(self, name: str) -> str:
        words = [w for w in re.split(r"[\s-]+", norm(name)) if w]
        return "".join(w[0] for w in words) if len(words) > 1 else ""

    def matches(self, ref: str, rayon: str) -> bool:
        r, n = norm(ref), norm(rayon)
        if not r or not n:
            return False
        abbr = self.cfg.abreviations.get(rayon)
        if abbr and norm(abbr) == r:
            return True
        if r == n or r == self.initials(rayon):
            return True
        # « Litté » ↔ « Littérature », « Jeunesse » ↔ « Caisse Jeunesse »
        return len(r) >= 3 and (n.startswith(r) or f" {r}" in f" {n}")

    def resolve(self, ref: str) -> str | None:
        hits = [name for name in self.names if self.matches(ref, name)]
        if not hits:
            return None
        exact = [h for h in hits if norm(h) == norm(ref)]
        return (exact or hits)[0]

    def abbreviation(self, rayon: str) -> str:
        if rayon in self.cfg.abreviations:
            return self.cfg.abreviations[rayon]
        learned = [(n, t) for (r, t), n in self.learned.items() if r == rayon]
        if learned:
            return max(learned)[1]
        return self.initials(rayon).upper() or rayon


def classify(text: str, rayons: Rayons | None, style=None) -> Cell:
    t = (text or "").strip()
    if not t:
        return Cell(text, VIDE, style=style)
    hrs = parse_hours(t)
    if hrs:
        return Cell(text, HEURES, hrs[0], hrs[1], style=style)
    n = norm(t)
    if n.startswith("repos"):
        return Cell(text, REPOS, style=style)
    if n.startswith(("conge", "cp", "maladie", "arret", "absent", "ferie", "ferme", "rtt")):
        return Cell(text, CONGES, style=style)
    if rayons:
        r = rayons.resolve(t)
        if r:
            return Cell(text, RENVOI, rayon=r, style=style)
    return Cell(text, AUTRE, style=style)


# ---------------------------------------------------------------------------
# Personnes
# ---------------------------------------------------------------------------

class People:
    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.alias = {norm(k): v for k, v in cfg.alias.items()}
        self.direction = {norm(self.canonical(d)) for d in cfg.direction}
        self.exempt = {norm(self.canonical(d)) for d in cfg.hors_alarme}

    def canonical(self, name: str) -> str:
        return self.alias.get(norm(name), name.strip())

    def key(self, name: str) -> str:
        return norm(self.canonical(name))

    def split(self, cell: str) -> list[str]:
        """« Prénom/Prénom » → ['Prénom', 'Prénom']"""
        return [self.canonical(p) for p in re.split(r"[/&+]| et ", cell) if p.strip()]

    def is_direction(self, key: str) -> bool:
        return key in self.direction


# ---------------------------------------------------------------------------
# Semaine
# ---------------------------------------------------------------------------

@dataclass
class Row:
    r: int
    rayon: str | None
    name: str
    persons: list[str]           # noms canoniques
    keys: list[str]
    cells: dict[int, Cell]       # jour (0..6) → cellule
    notes: list[str] = field(default_factory=list)
    name_style: str | None = None

    @property
    def single(self) -> str | None:
        return self.keys[0] if len(self.keys) == 1 else None

    @property
    def placeholder(self) -> bool:
        return norm(self.name) == norm(PLACEHOLDER)

    @property
    def relays_only(self) -> bool:
        """Que des renvois vers d'autres rayons (avec repos, congés ou cases vides) : la personne
        ne travaille pas dans ce rayon cette semaine."""
        kinds = {c.kind for c in self.cells.values()}
        return RENVOI in kinds and kinds <= {RENVOI, VIDE, REPOS, CONGES}


@dataclass
class Issue:
    level: str        # "alarme" | "attention" | "info"
    person: str
    day: int | None
    message: str
    rows: list[int] = field(default_factory=list)


@dataclass
class PersonWeek:
    key: str
    name: str
    direction: bool
    exempt: bool = False     # dépasse 35h normalement (réglage hors_alarme)
    rows: list[Row] = field(default_factory=list)
    minutes: dict[int, int] = field(default_factory=dict)
    unknown: dict[int, str] = field(default_factory=dict)   # jour → libellé sans horaire
    status: dict[int, str] = field(default_factory=dict)    # jour → REPOS / CONGES / ...
    complement: dict[int, int] = field(default_factory=dict)  # jour COM → minutes comptées

    @property
    def total(self) -> int:
        return sum(self.minutes.values())


@dataclass
class Week:
    sheet: Sheet
    number: int
    title_r: int
    title: str
    start: dt.date | None
    day_cols: dict[int, int]
    header_r: int
    rows: list[Row]
    rayon_spans: list[tuple[str, int, int, str | None]]   # (nom, première ligne, dernière, couleur)
    notes: list[str]
    note_rows: list[tuple[int, str]] = field(default_factory=list)  # zone de notes sous le tableau
    notes_start: int = 0
    note_col: int = 1
    persons: dict[str, PersonWeek] = field(default_factory=dict)
    issues: list[Issue] = field(default_factory=list)

    @property
    def conges(self) -> list[str]:
        m = re.search(r"\(([^)]*)\)?\s*$", self.title)
        return [p.strip() for p in m.group(1).split(",") if p.strip()] if m else []

    @property
    def note_text(self) -> str:
        """Notes sous le tableau, une ligne du tableur par ligne (lignes vides gardées)."""
        if not self.note_rows:
            return ""
        texts = dict(self.note_rows)
        return "\n".join(texts.get(r, "") for r in range(self.notes_start, self.note_rows[-1][0] + 1))

    def date(self, day: int) -> dt.date | None:
        return self.start + dt.timedelta(days=day) if self.start else None

    @property
    def label(self) -> str:
        if self.start:
            end = self.start + dt.timedelta(days=5)
            return f"{self.start.day}/{self.start.month:02d} → {end.day}/{end.month:02d}"
        return self.sheet.name


def parse_title_date(title: str, year: int | None, month: int | None) -> dt.date | None:
    m = TITLE_DATES.search(title or "")
    if not m or not year:
        return None
    d, mo = int(m.group(1)), int(m.group(2))
    y = year
    if month == 1 and mo == 12:
        y -= 1
    elif month == 12 and mo == 1:
        y += 1
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def parse_week(sheet: Sheet, number: int, cfg: Config, people: People, rayons: Rayons | None,
               year=None, month=None) -> Week:
    grid = sheet.grid()
    title_r, title = 0, ""
    header_r, day_cols = None, {}
    for r, row in enumerate(grid[:10]):
        for c, t in enumerate(row):
            if not title and norm(t).startswith("semaine"):
                title_r, title = r, t
            if norm(t) == "lundi" and header_r is None:
                header_r = r
                for cc, tt in enumerate(row):
                    if norm(tt) in [norm(d) for d in DAYS]:
                        day_cols[[norm(d) for d in DAYS].index(norm(tt))] = cc
    if header_r is None:
        header_r, day_cols = 1, {i: 2 + i for i in range(7)}
    first_day_col = min(day_cols.values())
    last_day_col = max(day_cols.values())
    name_col = max(0, first_day_col - 1)
    rayon_col = max(0, name_col - 1)

    rows, notes, spans = [], [], []
    cur_rayon, span_end, label_r = None, -1, None
    for r in range(header_r + 1, len(grid)):
        row = grid[r] + [""] * 40
        a = row[rayon_col].strip() if rayon_col != name_col else ""
        if a and not sheet.covered(r, rayon_col):
            if cur_rayon:
                spans.append((cur_rayon, label_r, r - 1, sheet.style(label_r, rayon_col)))
            cur_rayon, label_r = a, r
            span_end = r + sheet.row_span(r, rayon_col) - 1
        name = row[name_col].strip()
        day_texts = {d: row[c] for d, c in day_cols.items()}
        extra = [t.strip() for t in row[last_day_col + 1:] if t.strip()]
        in_span = cur_rayon is not None and (r <= span_end or sheet.covered(r, rayon_col))
        if not name and not any(t.strip() for t in day_texts.values()) and not a:
            if cur_rayon and r > span_end:
                spans.append((cur_rayon, label_r, r - 1, sheet.style(label_r, rayon_col)))
                cur_rayon = None
            notes.extend(extra)
            continue
        if not in_span and not a and cur_rayon and r > span_end:
            # ligne hors fusion : on garde le rayon courant tant qu'aucune ligne vide ne coupe
            in_span = True
        if name and (in_span or a):
            persons = people.split(name)
            cells = {d: classify(t, rayons, sheet.style(r, day_cols[d])) for d, t in day_texts.items()}
            rows.append(Row(r, cur_rayon, name, persons, [people.key(p) for p in persons], cells,
                            extra, sheet.style(r, name_col)))
        elif name or extra:
            notes.append(" ".join([name] + extra).strip())
    if cur_rayon:
        last = rows[-1].r if rows and rows[-1].rayon == cur_rayon else label_r
        spans.append((cur_rayon, label_r, max(last, label_r), sheet.style(label_r, rayon_col)))

    # zone de notes : les lignes sous le tableau (texte de toutes les colonnes)
    end = max([r.r for r in rows] + [b for _n, _a, b, _s in spans] + [header_r])
    note_rows = []
    for r in range(end + 1, len(grid)):
        text = " ".join(t.replace("\n", " ").strip() for t in grid[r] if t.strip())
        if text:
            note_rows.append((r, text))
    notes_start = note_rows[0][0] if note_rows else end + 3

    start = parse_title_date(title, year, month)
    return Week(sheet, number, title_r, title, start, day_cols, header_r, rows, spans, notes,
                note_rows, notes_start, name_col)


# ---------------------------------------------------------------------------
# Analyse
# ---------------------------------------------------------------------------

def worked_minutes(cell: Cell, cfg: Config) -> int:
    span = cell.span
    if span > cfg.pause_seuil_minutes:
        span -= cfg.pause_minutes
    return max(0, span)


def analyse_week(week: Week, cfg: Config, people: People, rayons: Rayons):
    persons: dict[str, PersonWeek] = {}
    for row in week.rows:
        if row.placeholder:
            continue  # stand de paquets pas encore pourvu
        for name, key in zip(row.persons, row.keys):
            pw = persons.get(key)
            if pw is None:
                pw = persons[key] = PersonWeek(key, name, people.is_direction(key), key in people.exempt)
            pw.rows.append(row)
    issues: list[Issue] = []
    alarm = cfg.alarme_heures * 60
    for pw in persons.values():
        for d in week.day_cols:
            entries = [(row, row.cells[d]) for row in pw.rows if d in row.cells]
            day = DAYS_SHORT[d]
            for row, c in entries:
                if c.kind in (HEURES, AUTRE) and any(norm(c.text).startswith(v) for v in cfg.variables):
                    known = " (horaire précisé)" if c.kind == HEURES else " · durée à préciser"
                    issues.append(Issue("evenement", pw.name, d, f"{day} · {c.text.strip()}{known}", [row.r]))
            hours = [(row, c) for row, c in entries if c.kind == HEURES]
            stops = [(row, c) for row, c in entries if c.kind in (REPOS, CONGES)]
            refs = [(row, c) for row, c in entries if c.kind == RENVOI]
            other = [(row, c) for row, c in entries if c.kind == AUTRE]
            pw.minutes[d] = sum(worked_minutes(c, cfg) for _, c in hours)
            if stops and not hours:
                pw.status[d] = stops[0][1].kind
            day = DAYS_SHORT[d]
            # chevauchements entre deux lignes
            ordered = sorted(hours, key=lambda rc: rc[1].start)
            for (r1, c1), (r2, c2) in zip(ordered, ordered[1:]):
                if c2.start < c1.end:
                    issues.append(Issue("attention", pw.name, d,
                                        f"{day} · deux horaires qui se chevauchent "
                                        f"({c1.text.strip()} en {r1.rayon}, {c2.text.strip()} en {r2.rayon})",
                                        [r1.r, r2.r]))
            if hours and stops and not pw.direction:
                issues.append(Issue("attention", pw.name, d,
                                    f"{day} · horaire et {stops[0][1].text.strip()} le même jour",
                                    [r.r for r, _ in hours + stops]))
            if refs and not hours:
                pw.unknown[d] = refs[0][1].text.strip()
                issues.append(Issue("attention", pw.name, d,
                                    f"{day} · renvoi « {refs[0][1].text.strip()} » mais aucun horaire saisi",
                                    [row.r for row, _ in refs]))
            for row, c in refs:
                if not hours:
                    continue
                elif not any(rayons.matches(c.text, r.rayon or "") or r.rayon == c.rayon for r, _ in hours):
                    where = ", ".join(sorted({r.rayon or "?" for r, _ in hours}))
                    issues.append(Issue("attention", pw.name, d,
                                        f"{day} · la ligne {row.rayon} renvoie vers « {c.text.strip()} » "
                                        f"mais l'horaire est en {where}", [row.r]))
            for row, c in other:
                forfait = cfg.forfaits.get(norm(c.text))
                if not hours and norm(c.text) in cfg.complement:
                    pw.complement[d] = 0  # calculé en fin de semaine
                elif not hours and forfait:
                    pw.minutes[d] += int(forfait * 60)
                elif not hours and not pw.direction:
                    pw.unknown[d] = c.text.strip()
                    if any(norm(c.text).startswith(v) for v in cfg.variables):
                        continue  # réunion, vente extérieure : durée connue après coup, normal
                    issues.append(Issue("info", pw.name, d,
                                        f"{day} · « {c.text.strip()} » sans horaire, non compté", [row.r]))
            if pw.minutes[d] > cfg.max_heures_jour * 60 and not pw.direction:
                issues.append(Issue("attention", pw.name, d,
                                    f"{day} · {fmt_minutes(pw.minutes[d])} dans la journée", [r.r for r, _ in hours]))
        if pw.complement:
            # journées de communication : elles complètent les 35h
            missing = max(0, int(alarm) - pw.total)
            days = sorted(pw.complement)
            share, rest = divmod(missing, len(days))
            for i, d in enumerate(days):
                pw.complement[d] = share + (rest if i == len(days) - 1 else 0)
                pw.minutes[d] += pw.complement[d]
        if not pw.direction and not pw.exempt and pw.total > alarm:
            issues.append(Issue("alarme", pw.name, None,
                                f"{fmt_minutes(pw.total)} sur la semaine (> {fmt_minutes(alarm)})",
                                [r.r for r in pw.rows]))
    order = {"alarme": 0, "attention": 1, "evenement": 2, "info": 3}
    issues.sort(key=lambda i: (order[i.level], norm(i.person), i.day if i.day is not None else -1))
    week.persons, week.issues = persons, issues


# ---------------------------------------------------------------------------
# Fichier mensuel
# ---------------------------------------------------------------------------

FILE_RE = re.compile(r"planning\s+(\S+)\s+(\d{4})", re.I)


def month_of_filename(path: str):
    m = FILE_RE.search(os.path.basename(path))
    if not m:
        return None, None
    mname = norm(m.group(1))
    months = [norm(x) for x in MONTHS]
    month = months.index(mname) + 1 if mname in months else None
    return int(m.group(2)), month


class Planning:
    def __init__(self, path: str, cfg: Config):
        self.path = path
        self.cfg = cfg
        self.doc = OdsDoc(path)
        self.year, self.month = month_of_filename(path)
        self.reparse()

    def week_sheets(self):
        out = []
        for sh in self.doc.sheets():
            m = WEEK_SHEET.match(sh.name)
            if m:
                out.append((int(m.group(1)), sh))
        return out

    def reparse(self):
        self.people = People(self.cfg)
        sheets = self.week_sheets()
        # 1er passage : noms de rayons
        names = []
        for n, sh in sheets:
            w = parse_week(sh, n, self.cfg, self.people, None, self.year, self.month)
            for name, *_ in w.rayon_spans:
                if name not in names:
                    names.append(name)
        self.rayons = Rayons(names, self.cfg)
        self.weeks = [parse_week(sh, n, self.cfg, self.people, self.rayons, self.year, self.month)
                      for n, sh in sheets]
        for w in self.weeks:
            for row in w.rows:
                for c in row.cells.values():
                    if c.kind == RENVOI:
                        self.rayons.learned[(c.rayon, c.text.strip())] += 1
            analyse_week(w, self.cfg, self.people, self.rayons)
        self.rayon_colors = {}
        for w in self.weeks:
            for name, _a, _b, style in w.rayon_spans:
                if name not in self.rayon_colors:
                    self.rayon_colors[name] = self.doc.style_background(style)

    @property
    def title(self) -> str:
        if self.month:
            return f"{MONTHS[self.month - 1].capitalize()} {self.year}"
        return os.path.basename(self.path)

    # -- styles ------------------------------------------------------------
    def style_for(self, week: Week, row: Row, cell: Cell) -> str | None:
        """Style à appliquer à une cellule selon les habitudes du fichier."""
        if cell.kind in (CONGES, AUTRE) and not norm(cell.text).startswith(("ferie", "ferme")):
            want = norm(cell.text)
            counts = Counter()
            for w in self.weeks:
                for rw in w.rows:
                    for c in rw.cells.values():
                        if c.kind == cell.kind and (cell.kind == CONGES or norm(c.text) == want) and c.style:
                            counts[c.style] += 1
            if counts:
                return counts.most_common(1)[0][0]
        return self.base_style(week, row)

    def base_style(self, week: Week, row: Row) -> str | None:
        special = self.special_styles()
        counts = Counter(c.style for c in row.cells.values()
                         if c.style and c.style not in special and c.kind != VIDE)
        if not counts:
            for rw in week.rows:
                if rw.rayon == row.rayon:
                    counts.update(c.style for c in rw.cells.values()
                                  if c.style and c.style not in special and c.kind != VIDE)
        if not counts:  # ligne encore vide (ex. stand de paquets) : le style de ses cases
            counts.update(c.style for c in row.cells.values() if c.style and c.style not in special)
        if counts:
            return counts.most_common(1)[0][0]
        return row.name_style

    def special_styles(self) -> set:
        styles = set()
        for w in self.weeks:
            for rw in w.rows:
                base = Counter(c.style for c in rw.cells.values() if c.kind in (HEURES, REPOS))
                main = base.most_common(1)[0][0] if base else None
                for c in rw.cells.values():
                    if c.kind in (CONGES, AUTRE) and c.style and c.style != main:
                        styles.add(c.style)
        return styles

    # -- récap ---------------------------------------------------------------
    def month_summary(self):
        """{clé: (nom, direction, [minutes par semaine ou None])}"""
        out = {}
        for i, w in enumerate(self.weeks):
            for key, pw in w.persons.items():
                if key not in out:
                    out[key] = [pw.name, pw.direction, [None] * len(self.weeks), {}, pw.exempt]
                out[key][2][i] = pw.total
                out[key][3][i] = bool(pw.unknown)
        return out


def expand_shortcut(t: str, raccourcis: dict[str, str]) -> str:
    """« j » → « 10-19 », « R 14-17 » → « Réunion 14-17 » (casse respectée)."""
    if t in raccourcis:
        return raccourcis[t]
    m = re.fullmatch(r"(\S+?)\s*(\d.*)", t)
    if m and m.group(1) in raccourcis and not parse_hours(raccourcis[m.group(1)]):
        return f"{raccourcis[m.group(1)]} {m.group(2)}"
    return t


# « 14 16 », « 14h 16h30 », « 14 à 16 », « de 14h à 16h », « 14/16 » : deux heures sans tiret
LOOSE_HOURS = re.compile(
    r"(?<![\d:])(?:de\s+)?(\d{1,2})\s*(?:[hH:]\s*(\d{2})?)?\s*(?:\s|à|a\b|/)\s*"
    r"(\d{1,2})\s*(?:[hH:]\s*(\d{2})?)?(?![\d:])", re.I)


def loose_hours(t: str) -> str:
    """Écrit avec un tiret un horaire tapé sans (« 14 16 » → « 14-16 »), s'il n'y en a pas déjà un."""
    if HOURS.search(t):
        return t
    m = LOOSE_HOURS.search(t)
    if not m:
        return t
    h1, m1, h2, m2 = m.groups()
    a, b = int(h1) * 60 + int(m1 or 0), int(h2) * 60 + int(m2 or 0)
    if not (0 <= a < b <= 24 * 60):
        return t
    return t[: m.start()] + fmt_range(a, b) + t[m.end():]


def normalize_input(text: str, rayons: Rayons) -> str:
    """Ce que l'on tape → ce que l'on écrit dans la cellule, au format maison."""
    t = text.strip()
    if not t:
        return ""
    t = loose_hours(expand_shortcut(t, rayons.cfg.raccourcis))
    n = norm(t)
    if n in ("r", "repos"):
        return "REPOS"
    if n in ("c", "cp", "conge", "conges"):
        return "CONGES"
    if n in ("com", "comm", "communication"):
        return "COM"
    if n in ("arret", "arret maladie", "maladie", "arret de travail"):
        return "ARRET"   # pas écrit tel quel : l'appli demande la fin et le remplaçant
    if n in ("ferie", "jour ferie"):
        return "FERIE"
    if n in ("fermeture", "ferme", "magasin ferme"):
        return "FERMETURE"
    hrs = parse_hours(t)
    if hrs and HOURS.fullmatch(t.replace(" ", "")):
        return fmt_range(*hrs)
    if hrs:  # « Réunion 10-12 » : on normalise juste la partie horaire
        m = HOURS.search(t)
        return (t[: m.start()] + fmt_range(*hrs) + t[m.end():]).strip()
    r = rayons.resolve(t)
    if r and len(t) <= 12:
        # on réutilise l'écriture habituelle de ce renvoi
        for (ray, txt), _n in rayons.learned.most_common():
            if ray == r and norm(txt) == n:
                return txt
        return rayons.abbreviation(r) if norm(rayons.abbreviation(r)) == n else t
    return t


def christmas_sunday(day: dt.date | None) -> bool:
    """Un des deux dimanches avant Noël (le magasin ouvre) : colonne dimanche toujours affichée."""
    if not day or day.weekday() != 6:
        return False
    noel = dt.date(day.year, 12, 25)
    last = noel - dt.timedelta(days=(noel.weekday() + 1) % 7 or 7)
    return day in (last, last - dt.timedelta(days=7))


def french_holidays(year: int) -> dict[dt.date, str]:
    a, b, c = year % 19, year // 100, year % 100
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month, day = divmod(h + l - 7 * m + 114, 31)
    easter = dt.date(year, month, day + 1)
    return {
        dt.date(year, 1, 1): "Jour de l'an",
        easter + dt.timedelta(days=1): "Lundi de Pâques",
        dt.date(year, 5, 1): "Fête du travail",
        dt.date(year, 5, 8): "8 mai",
        easter + dt.timedelta(days=39): "Ascension",
        easter + dt.timedelta(days=50): "Lundi de Pentecôte",
        dt.date(year, 7, 14): "14 juillet",
        dt.date(year, 8, 15): "Assomption",
        dt.date(year, 11, 1): "Toussaint",
        dt.date(year, 11, 11): "Armistice",
        dt.date(year, 12, 25): "Noël",
    }
