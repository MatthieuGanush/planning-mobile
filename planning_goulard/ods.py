"""Lecture / écriture chirurgicale d'un fichier .ods.

On ne touche qu'au texte et au style des cellules (et aux lignes quand on
ajoute/retire une personne) : tout le reste du fichier — mise en forme,
largeurs, fusions, réglages LibreOffice — est réécrit octet pour octet.
"""

from __future__ import annotations

import copy
import io
import zipfile

from lxml import etree

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "calcext": "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
}


def q(prefix: str, name: str) -> str:
    return "{%s}%s" % (NS[prefix], name)


ROW = q("table", "table-row")
CELL = q("table", "table-cell")
COVERED = q("table", "covered-table-cell")
ROWS_REP = q("table", "number-rows-repeated")
COLS_REP = q("table", "number-columns-repeated")
ROWS_SPAN = q("table", "number-rows-spanned")
COLS_SPAN = q("table", "number-columns-spanned")
STYLE = q("table", "style-name")
P = q("text", "p")
ROW_CONTAINERS = {q("table", n) for n in ("table-row-group", "table-header-rows", "table-rows")}

MAX_ROWS = 400
MAX_COLS = 40


def _text_of(cell) -> str:
    """Texte d'une cellule, en gérant <text:s/>, tabulations et sauts de ligne.

    Seuls les paragraphes de la cellule : pas le texte d'un commentaire (office:annotation)."""
    parts = []
    for p in cell.findall(P):
        buf = []

        def walk(el):
            if el.text:
                buf.append(el.text)
            for child in el:
                tag = etree.QName(child).localname
                if tag == "s":
                    buf.append(" " * int(child.get(q("text", "c"), "1")))
                elif tag == "tab":
                    buf.append("\t")
                elif tag == "line-break":
                    buf.append("\n")
                else:
                    walk(child)
                if child.tail:
                    buf.append(child.tail)

        walk(p)
        parts.append("".join(buf))
    return "\n".join(parts)


class Sheet:
    def __init__(self, doc: "OdsDoc", table):
        self.doc = doc
        self.table = table
        self._rows = None

    @property
    def name(self) -> str:
        return self.table.get(q("table", "name"))

    @name.setter
    def name(self, value: str):
        self.table.set(q("table", "name"), value)

    # -- index -----------------------------------------------------------
    def _row_elements(self):
        def walk(parent):
            for child in parent:
                if child.tag == ROW:
                    yield child
                elif child.tag in ROW_CONTAINERS:
                    yield from walk(child)

        return walk(self.table)

    def _index(self):
        if self._rows is None:
            rows = []
            for el in self._row_elements():
                n = int(el.get(ROWS_REP, "1"))
                for k in range(min(n, MAX_ROWS - len(rows))):
                    rows.append((el, k))
                if len(rows) >= MAX_ROWS:
                    break
            self._rows = rows
        return self._rows

    def invalidate(self):
        self._rows = None

    @staticmethod
    def _cells(row_el):
        cells = []
        for el in row_el:
            if el.tag not in (CELL, COVERED):
                continue
            n = int(el.get(COLS_REP, "1"))
            for k in range(min(n, MAX_COLS - len(cells))):
                cells.append((el, k))
            if len(cells) >= MAX_COLS:
                break
        return cells

    @property
    def nrows(self) -> int:
        return len(self._index())

    def cell_el(self, r: int, c: int):
        rows = self._index()
        if r >= len(rows):
            return None
        cells = self._cells(rows[r][0])
        if c >= len(cells):
            return None
        return cells[c][0]

    # -- lecture ---------------------------------------------------------
    def text(self, r: int, c: int) -> str:
        el = self.cell_el(r, c)
        return "" if el is None or el.tag == COVERED else _text_of(el)

    def style(self, r: int, c: int):
        el = self.cell_el(r, c)
        return None if el is None else el.get(STYLE)

    def covered(self, r: int, c: int) -> bool:
        el = self.cell_el(r, c)
        return el is not None and el.tag == COVERED

    def row_span(self, r: int, c: int) -> int:
        el = self.cell_el(r, c)
        return 1 if el is None else int(el.get(ROWS_SPAN, "1"))

    def grid(self, ncols: int = MAX_COLS):
        """Liste de lignes de textes (jusqu'à la dernière ligne non vide)."""
        out = []
        for el, _ in self._index():
            row = []
            for cel, _k in self._cells(el)[:ncols]:
                row.append("" if cel.tag == COVERED else _text_of(cel))
            out.append(row)
        while out and not any(t.strip() for t in out[-1]):
            out.pop()
        return out

    # -- découpage des répétitions -----------------------------------------
    def _split_row(self, r: int):
        el, k = self._index()[r]
        n = int(el.get(ROWS_REP, "1"))
        if n > 1:
            if k > 0:
                before = copy.deepcopy(el)
                before.set(ROWS_REP, str(k))
                el.addprevious(before)
            if n - k - 1 > 0:
                after = copy.deepcopy(el)
                after.set(ROWS_REP, str(n - k - 1))
                el.addnext(after)
            el.attrib.pop(ROWS_REP, None)
            self.invalidate()
        return el

    def _split_cell(self, row_el, c: int):
        cells = self._cells(row_el)
        while c >= len(cells):  # ligne trop courte : on la prolonge
            row_el.append(etree.Element(CELL))
            cells = self._cells(row_el)
        el, k = cells[c]
        n = int(el.get(COLS_REP, "1"))
        if n > 1:
            if k > 0:
                before = copy.deepcopy(el)
                before.set(COLS_REP, str(k))
                el.addprevious(before)
            if n - k - 1 > 0:
                after = copy.deepcopy(el)
                after.set(COLS_REP, str(n - k - 1))
                el.addnext(after)
            el.attrib.pop(COLS_REP, None)
        return el

    # -- écriture --------------------------------------------------------
    def set(self, r: int, c: int, value: str, style: str | None = None):
        row_el = self._split_row(r)
        el = self._split_cell(row_el, c)
        if el.tag == COVERED:
            raise ValueError("cellule fusionnée")
        for child in list(el):
            if child.tag == P or etree.QName(child).namespace == NS["text"]:
                el.remove(child)
        for attr in (q("office", "value"), q("office", "date-value"), q("office", "time-value"),
                     q("office", "boolean-value"), q("table", "formula")):
            el.attrib.pop(attr, None)
        if value:
            el.set(q("office", "value-type"), "string")
            el.set(q("calcext", "value-type"), "string")
            lines = value.split("\n")
            for line in lines:
                p = etree.SubElement(el, P)
                p.text = line
        else:
            el.attrib.pop(q("office", "value-type"), None)
            el.attrib.pop(q("calcext", "value-type"), None)
        if style:
            el.set(STYLE, style)

    def insert_row_like(self, template_r: int, after_r: int) -> int:
        """Insère après `after_r` une copie de la ligne `template_r` (fusions gérées)."""
        tpl = self._split_row(template_r)
        anchor = self._split_row(after_r)
        new = copy.deepcopy(tpl)
        new.attrib.pop(ROWS_REP, None)
        # Colonnes fusionnées verticalement : la nouvelle ligne doit être "couverte"
        # si elle tombe à l'intérieur d'une fusion, et la fusion s'agrandit.
        for c in range(len(self._cells(new))):
            label_r = self.span_owner(after_r + 1, c, include_end=True)
            cells = self._cells(new)
            el, _ = cells[c]
            if label_r is not None:
                owner = self._split_cell(self._split_row(label_r), c)
                owner.set(ROWS_SPAN, str(int(owner.get(ROWS_SPAN, "1")) + 1))
                if el.tag != COVERED:
                    el = self._split_cell(new, c)
                    cov = etree.Element(COVERED)
                    el.addprevious(cov)
                    new.remove(el)
            elif el.tag == COVERED:
                el = self._split_cell(new, c)
                plain = etree.Element(CELL)
                el.addprevious(plain)
                new.remove(el)
        anchor.addnext(new)
        self.invalidate()
        return after_r + 1

    def insert_row_plain(self, template_r: int, after_r: int) -> int:
        """Insère après `after_r` une copie de la ligne `template_r`, hors de toute fusion
        (début d'un nouveau bloc, ex. un rayon ajouté en bas du tableau)."""
        tpl = self._split_row(template_r)
        anchor = self._split_row(after_r)
        new = copy.deepcopy(tpl)
        new.attrib.pop(ROWS_REP, None)
        for c in range(len(self._cells(new))):
            el = self._split_cell(new, c)
            if el.tag == COVERED:
                plain = etree.Element(CELL)
                if el.get(STYLE):
                    plain.set(STYLE, el.get(STYLE))
                el.addprevious(plain)
                new.remove(el)
            else:
                el.attrib.pop(ROWS_SPAN, None)
        anchor.addnext(new)
        self.invalidate()
        return after_r + 1

    def merge_down(self, r: int, c: int, n: int):
        """Fusionne verticalement (r, c) avec les n-1 cellules du dessous."""
        owner = self._split_cell(self._split_row(r), c)
        if n > 1:
            owner.set(ROWS_SPAN, str(n))
            owner.set(COLS_SPAN, owner.get(COLS_SPAN, "1"))
        else:
            owner.attrib.pop(ROWS_SPAN, None)
        for rr in range(r + 1, r + n):
            el = self._split_cell(self._split_row(rr), c)
            if el.tag != COVERED:
                cov = etree.Element(COVERED)
                el.addprevious(cov)
                el.getparent().remove(el)
        self.invalidate()

    def span_owner(self, r: int, c: int, include_end: bool = False):
        """Ligne de la cellule fusionnée verticalement qui recouvre (r, c).

        Avec include_end, une ligne juste sous la fusion compte aussi (pour
        une insertion en fin de bloc)."""
        for rr in range(r - 1, -1, -1):
            el = self.cell_el(rr, c)
            if el is None:
                continue
            if el.tag == COVERED:
                continue
            span = int(el.get(ROWS_SPAN, "1"))
            end = rr + span - 1
            if span > 1 and (r <= end or (include_end and r == end + 1)):
                return rr
            return None
        return None

    def delete_row(self, r: int):
        row_el = self._split_row(r)
        cells = self._cells(row_el)
        for c, (el, _) in enumerate(cells):
            if el.tag == COVERED:
                owner_r = self.span_owner(r, c)
                if owner_r is not None:
                    owner = self._split_cell(self._split_row(owner_r), c)
                    owner.set(ROWS_SPAN, str(max(1, int(owner.get(ROWS_SPAN, "1")) - 1)))
            else:
                span = int(el.get(ROWS_SPAN, "1"))
                if span > 1:
                    # la cellule fusionnée descend d'une ligne
                    nxt = self._split_row(r + 1)
                    target = self._split_cell(nxt, c)
                    moved = copy.deepcopy(self._split_cell(row_el, c))
                    moved.set(ROWS_SPAN, str(span - 1))
                    target.addprevious(moved)
                    nxt.remove(target)
                    self.invalidate()
        row_el = self._split_row(r)
        row_el.getparent().remove(row_el)
        self.invalidate()


class OdsDoc:
    def __init__(self, source: str | bytes):
        self.path = source if isinstance(source, str) else None
        with zipfile.ZipFile(io.BytesIO(source) if isinstance(source, bytes) else source) as z:
            self._entries = [(info, z.read(info.filename)) for info in z.infolist()]
        content = dict((i.filename, d) for i, d in self._entries)["content.xml"]
        parser = etree.XMLParser(remove_blank_text=False, huge_tree=True)
        self.root = etree.fromstring(content, parser)
        self._bg_cache = None

    @property
    def spreadsheet(self):
        return self.root.find(".//" + q("office", "spreadsheet"))

    def sheets(self):
        return [Sheet(self, t) for t in self.spreadsheet.findall(q("table", "table"))]

    def style_background(self, style_name: str | None):
        if self._bg_cache is None:
            self._bg_cache = {}
            auto = self.root.find(q("office", "automatic-styles"))
            if auto is not None:
                for st in auto.findall(q("style", "style")):
                    props = st.find(q("style", "table-cell-properties"))
                    if props is not None:
                        bg = props.get(q("fo", "background-color"))
                        if bg and bg.startswith("#"):
                            self._bg_cache[st.get(q("style", "name"))] = bg
        return self._bg_cache.get(style_name)

    def recolored_style(self, style_name: str | None, color: str) -> str | None:
        """Copie du style de cellule `style_name` avec un autre fond (créée une seule fois)."""
        auto = self.root.find(q("office", "automatic-styles"))
        if auto is None or not style_name:
            return style_name
        name = f"{style_name}-{color.lstrip('#').lower()}"
        styles = {st.get(q("style", "name")): st for st in auto.findall(q("style", "style"))}
        if name in styles:
            return name
        src = styles.get(style_name)
        if src is None:
            return style_name
        st = copy.deepcopy(src)
        st.set(q("style", "name"), name)
        props = st.find(q("style", "table-cell-properties"))
        if props is None:
            props = etree.SubElement(st, q("style", "table-cell-properties"))
            st.insert(0, props)
        props.set(q("fo", "background-color"), color)
        src.addnext(st)
        self._bg_cache = None
        return name

    def snapshot(self) -> bytes:
        return etree.tostring(self.root)

    def restore(self, data: bytes):
        self.root = etree.fromstring(data, etree.XMLParser(huge_tree=True))
        self._bg_cache = None

    def replace_entry(self, name: str, data: bytes):
        self._entries = [(i, data if i.filename == name else d) for i, d in self._entries]

    def entry(self, name: str) -> bytes | None:
        for i, d in self._entries:
            if i.filename == name:
                return d
        return None

    def to_bytes(self) -> bytes:
        content = etree.tostring(self.root, xml_declaration=True, encoding="UTF-8")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            for info, data in self._entries:
                if info.filename == "content.xml":
                    data = content
                if info.filename == "mimetype":
                    z.writestr(info, data, compress_type=zipfile.ZIP_STORED)
                else:
                    z.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
        return buf.getvalue()
