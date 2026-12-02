# -*- coding: utf-8 -*-
"""Anonymisation de classeurs Excel (.xlsx) — structure préservée.

Toutes les feuilles sont parcourues ; seules les valeurs littérales
(chaînes) des cellules sont anonymisées — les formules ne sont pas modifiées
pour ne pas casser les calculs. Les en-têtes/pieds d'impression des feuilles
sont également traités.

La re-sauvegarde openpyxl conserve les autres cellules (formats, colonnes,
feuilles) : la structure du classeur est intacte.
"""
from __future__ import annotations

import io
import zipfile

from openpyxl import load_workbook

from .detect import Entity
from .mapping import Mapping, replace_text

XLSX_SUFFIX = ".xlsx"

MEDIA_PREFIXES = ("xl/media/", "xl/charts/", "xl/drawings/")


def has_media_or_charts(doc_bytes: bytes) -> bool:
    """Vrai si le classeur contient images/graphiques dans le zip xlsx.

    openpyxl ne préserve ni les uns ni les autres au load+save : la présence
    est détectée à l'upload pour avertir l'utilisateur sous peine de perte de
    données invisible. Ils ne sont volontairement pas préservés.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(doc_bytes)) as archive:
            return any(
                name.startswith(MEDIA_PREFIXES) for name in archive.namelist()
            )
    except (zipfile.BadZipFile, OSError):
        return False


def extract_texts(workbook) -> list[str]:
    texts: list[str] = []
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip():
                    texts.append(cell.value)
        for header_footer in (
            ws.oddHeader, ws.oddFooter,
            ws.evenHeader, ws.evenFooter,
            ws.firstHeader, ws.firstFooter,
        ):
            for part in (header_footer.left, header_footer.center, header_footer.right):
                if part is not None and part.text and part.text.strip():
                    texts.append(part.text)
    return texts


def _header_footer_texts(ws):
    for header_footer in (
        ws.oddHeader, ws.oddFooter,
        ws.evenHeader, ws.evenFooter,
        ws.firstHeader, ws.firstFooter,
    ):
        for part in (header_footer.left, header_footer.center, header_footer.right):
            yield part


def anonymize(workbook, entities: list[Entity], mapping: Mapping, mode: str) -> int:
    count = 0
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or not value:
                    continue
                if cell.data_type == "f":
                    continue  # formule : ne pas modifier
                new_value, replaced = replace_text(value, entities, mapping, mode)
                if replaced:
                    cell.value = new_value
                    count += replaced
        for part in _header_footer_texts(ws):
            text = part.text if part is not None else None
            if not text:
                continue
            new_text, replaced = replace_text(text, entities, mapping, mode)
            if replaced:
                part.text = new_text
                count += replaced
    return count


def load_workbook_from_bytes(doc_bytes: bytes):
    return load_workbook(io.BytesIO(doc_bytes), data_only=False)


def extract_xlsx_texts(doc_bytes: bytes) -> list[str]:
    return extract_texts(load_workbook_from_bytes(doc_bytes))


def anonymize_xlsx(doc_bytes: bytes, entities: list[Entity], mapping: Mapping,
                   mode: str) -> tuple[bytes, int]:
    """Anonymise un .xlsx. Retourne (octets du nouveau classeur, cellules traitées)."""
    workbook = load_workbook_from_bytes(doc_bytes)
    count = anonymize(workbook, entities, mapping, mode)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue(), count
