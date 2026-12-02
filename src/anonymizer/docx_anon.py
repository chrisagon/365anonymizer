# -*- coding: utf-8 -*-
"""Anonymisation de documents Word (.docx) — mise en forme préservée.

Le remplacement est effectué au niveau des `run`s python-docx : quand une
entité chevauche plusieurs runs, le texte des runs touchés est fusionné puis
redistribué, de sorte que la mise en forme (gras, italique, styles, couleurs)
de tout ce qui n'est pas l'entité elle-même reste intacte.

Sont parcourus : TOUS les `w:p` de document.xml via une marche XPath complète
(tableaux y c. imbriqués, zones de texte w:txbxContent, blocs SDT), les
en-têtes/pieds de page de toutes les sections, et les parties annexes
footnotes.xml / endnotes.xml / comments.xml quand le document en a.
"""
from __future__ import annotations

import io

from docx.document import Document as _Document
from docx.text.paragraph import Paragraph

from .detect import Entity, find_matches
from .mapping import Mapping

DOCX_SUFFIX = ".docx"

# Parties annexes susceptibles de contenir des noms en clair.
_ANNEX_PART_SUFFIXES = ("footnotes.xml", "endnotes.xml", "comments.xml")

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W_NAMESPACES = {"w": _W_NS}


def _register_annex_part_classes() -> None:
    """Charge footnotes/endnotes/comments comme XmlPart (élément éditable).

    Sans enregistrement, python-docx les traite comme parties binaires
    génériques : ni lisibles via `.element`, ni persistées si modifiées.
    """
    from docx.opc.part import PartFactory, XmlPart

    for suffix in _ANNEX_PART_SUFFIXES:
        content_type = (
            "application/vnd.openxmlformats-officedocument.wordprocessingml."
            + suffix.removesuffix(".xml")
            + "+xml"
        )
        PartFactory.part_type_for.setdefault(content_type, XmlPart)


_register_annex_part_classes()


# --------------------------------------------------------------------------- #
# Parcours des paragraphes
# --------------------------------------------------------------------------- #

def _Paragraph_of(element) -> Paragraph:
    """Enveloppe un élément `w:p` — seul `._p` est utilisé en aval."""
    return Paragraph(element, None)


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


def _annex_paragraphs(doc):
    """Paragraphes des notes de bas de page, notes de fin et commentaires."""
    try:
        parts = doc.part.package.iter_parts()
    except Exception:
        return
    for part in parts:
        try:
            partname = str(part.partname)
        except Exception:
            continue
        if not partname.endswith(_ANNEX_PART_SUFFIXES):
            continue
        element = getattr(part, "element", None)
        if element is None:
            continue
        yield from element.xpath(".//w:p", namespaces=_W_NAMESPACES)


def iter_paragraphs(doc: _Document):
    """Tous les paragraphes : corps (tables, zones de texte, SDT…),
    en-têtes/pieds de page, notes et commentaires.

    Dédoublonné par élément lui-même (jamais par `id()`) : les proxies lxml
    peuvent être libérés puis voir leur id réutilisé par un autre nœud, ce qui
    sautait des paragraphes (bug d'en-tête). Le set garde les proxies vivants,
    donc leur identité stable ; un `w:p` n'est jamais traité deux fois.
    """
    seen: set = set()  # proxies d'éléments gardés vivants -> hachage stable

    # Corps complet : couvre tables (imbriquées comprises), zones de texte,
    # blocs SDT (pages de garde, TOC), et tout paragraphe ailleurs.
    for element in doc.element.body.xpath(".//w:p"):
        if element in seen:
            continue
        seen.add(element)
        yield _Paragraph_of(element)

    # En-têtes/pieds : même marche XPath élément, même ensemble de dédoublage.
    for container in _section_containers(doc):
        element = getattr(container, "_element", None)
        if element is None:  # pas de test de vérité : faux sur élément vide (lxml)
            element = getattr(container, "element", None)
        if element is None:
            continue
        for child in element.xpath(".//w:p"):
            if child in seen:
                continue
            seen.add(child)
            yield _Paragraph_of(child)

    for element in _annex_paragraphs(doc):
        if element in seen:
            continue
        seen.add(element)
        yield _Paragraph_of(element)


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
