# -*- coding: utf-8 -*-
"""Anonymisation de documents Word (.docx) — mise en forme préservée.

Le remplacement est effectué au niveau des `run`s python-docx : quand une
entité chevauche plusieurs runs, le texte des runs touchés est fusionné puis
redistribué, de sorte que la mise en forme (gras, italique, styles, couleurs)
de tout ce qui n'est pas l'entité elle-même reste intacte.

Sont parcourus : les paragraphes du corps, les cellules de tous les tableaux
(y compris imbriqués), et les en-têtes/pieds de page de toutes les sections.
"""
from __future__ import annotations

import io

from docx.document import Document as _Document
from docx.text.paragraph import Paragraph

from .detect import Entity, find_matches
from .mapping import Mapping

DOCX_SUFFIX = ".docx"


# --------------------------------------------------------------------------- #
# Parcours des paragraphes
# --------------------------------------------------------------------------- #

def _iter_table_paragraphs(table, seen_cells: set):
    for row in table.rows:
        for cell in row.cells:
            if id(cell._tc) in seen_cells:
                continue
            seen_cells.add(id(cell._tc))
            yield from cell.paragraphs
            for nested in cell.tables:
                yield from _iter_table_paragraphs(nested, seen_cells)


def _section_containers(doc):
    for section in doc.sections:
        for hf in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            try:
                if hf.is_linked_to_previous:
                    continue
            except Exception:
                continue
            yield hf


def iter_paragraphs(doc: _Document):
    """Tous les paragraphes : corps, tableaux, en-têtes/pieds de page."""
    seen_cells: set = set()
    yield from doc.paragraphs
    for table in doc.tables:
        yield from _iter_table_paragraphs(table, seen_cells)
    for container in _section_containers(doc):
        for paragraph in container.paragraphs:
            yield paragraph
        hf_cells: set = set()
        for table in container.tables:
            yield from _iter_table_paragraphs(table, hf_cells)


def paragraph_runs(paragraph: Paragraph):
    """Tous les runs XML du paragraphe, y compris ceux des hyperliens."""
    return paragraph._p.xpath(".//w:r")


def paragraph_text(paragraph: Paragraph) -> str:
    return "".join(r.text or "" for r in paragraph_runs(paragraph))


def extract_texts(doc: _Document) -> list[str]:
    return [paragraph_text(p) for p in iter_paragraphs(doc) if paragraph_text(p).strip()]


# --------------------------------------------------------------------------- #
# Remplacement préservant la mise en forme
# --------------------------------------------------------------------------- #

def replace_in_paragraph(paragraph: Paragraph, entities: list[Entity],
                         mapping: Mapping, mode: str) -> int:
    runs = paragraph_runs(paragraph)
    if not runs:
        return 0
    texts = [r.text or "" for r in runs]
    full = "".join(texts)
    matches = find_matches(full, entities)
    if not matches:
        return 0

    # Index de chaque run dans le texte complet.
    offsets: list[tuple[int, int]] = []
    position = 0
    for text in texts:
        offsets.append((position, position + len(text)))
        position += len(text)

    # Run « porteur » de chaque entité : celui qui recouvre le plus de
    # caractères de l'entité — le pseudonyme hérite de SA mise en forme
    # (ex. nom en gras). Les autres portions d'entité sont supprimées.
    def carrier_of(m) -> int:
        best_i, best_overlap = -1, -1
        for i, (a, b) in enumerate(offsets):
            if a < m.end and b > m.start and b > a:  # run non vide, recouvrant
                overlap = min(b, m.end) - max(a, m.start)
                if overlap > best_overlap:
                    best_i, best_overlap = i, overlap
        return best_i

    carriers = {m.start: carrier_of(m) for m in matches}

    # Réécriture run par run à partir du texte d'origine : toutes les entités
    # recouvrant un run sont appliquées en un seul passage (une entité peut
    # chevaucher plusieurs runs, et plusieurs entités un même run).
    for i, (a, b) in enumerate(offsets):
        if a == b:
            continue  # run vide
        chunk = texts[i]
        out: list[str] = []
        cursor = a
        changed = False
        for m in matches:
            overlap_start = max(m.start, a)
            overlap_end = min(m.end, b)
            if overlap_start >= overlap_end:
                continue  # aucune portion de cette entité dans ce run
            changed = True
            if overlap_start > cursor:
                out.append(chunk[cursor - a: overlap_start - a])
            if carriers[m.start] == i:
                out.append(mapping.pseudo_for(m.entity, mode))
            cursor = max(cursor, overlap_end)
        out.append(chunk[cursor - a:])
        if changed:
            runs[i].text = "".join(out)
    return len(matches)


def anonymize(doc: _Document, entities: list[Entity], mapping: Mapping, mode: str) -> int:
    """Anonymise tous les paragraphes. Retourne le nombre d'occurrences traitées."""
    total = 0
    for paragraph in iter_paragraphs(doc):
        # Ne toucher que les paragraphes dont le texte en contient au moins une
        # valeur d'entité (raccourci peu coûteux avant la recherche complète).
        text = paragraph_text(paragraph)
        if not text or not text.strip():
            continue
        if not any(e.value.lower() in text.lower() for e in entities):
            continue
        # Pré-attribution dans l'ordre de lecture : la numérotation suit
        # l'ordre de première apparition, pas l'ordre des remplacements.
        for m in find_matches(text, entities):
            mapping.get_or_assign(m.entity)
        total += replace_in_paragraph(paragraph, entities, mapping, mode)
    return total


# --------------------------------------------------------------------------- #
# Entrées sur octets
# --------------------------------------------------------------------------- #

def load_document(doc_bytes: bytes) -> _Document:
    from docx import Document as _load

    return _load(io.BytesIO(doc_bytes))


def extract_docx_texts(doc_bytes: bytes) -> list[str]:
    return extract_texts(load_document(doc_bytes))


def anonymize_docx(doc_bytes: bytes, entities: list[Entity], mapping: Mapping,
                   mode: str) -> tuple[bytes, int]:
    """Anonymise un .docx. Retourne (octets du nouveau document, occurrences)."""
    doc = load_document(doc_bytes)
    count = anonymize(doc, entities, mapping, mode)
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue(), count
