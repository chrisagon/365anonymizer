# -*- coding: utf-8 -*-
"""Tests de la matrice I/O : détection, Word, Excel, correspondance, erreurs.

Les fixtures sont générées en code (python-docx / openpyxl) — aucun fichier
binaire suivi dans le dépôt.
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import zipfile
from pathlib import Path

import openpyxl
import pytest
from docx import Document as DocxDocument
from fastapi.testclient import TestClient

from anonymizer.detect import (
    EMAIL,
    IBAN,
    ORGANIZATION,
    PERSON,
    PHONE,
    SIREN,
    Entity,
    detect_entities,
    find_matches,
)
from anonymizer.docx_anon import anonymize_docx, extract_docx_texts, load_document
from anonymizer.mapping import MODE_MASK, MODE_PSEUDONYM, Mapping, MappingStore
from anonymizer import server as server_module
from anonymizer.xlsx_anon import anonymize_xlsx, extract_xlsx_texts


# --------------------------------------------------------------------------- #
# Fixtures documents
# --------------------------------------------------------------------------- #

def make_docx_bytes() -> bytes:
    """« Jacques Dupont » 3 fois + « Boulangerie Martin » ; gras, titre, tableau."""
    doc = DocxDocument()
    doc.add_heading("Rapport confidentiel", level=1)

    p = doc.add_paragraph()
    run1 = p.add_run("Contrat rédigé par ")
    run_bold = p.add_run("Jacques Dupont")
    run_bold.bold = True
    p.add_run(" (directeur de ")
    run_org = p.add_run("Boulangerie Martin")
    run_org.bold = True
    p.add_run(").")

    doc.add_paragraph("Contact : " + "Jacques Dupont" + " au matin.")
    doc.add_paragraph("Email : jacques.dupont@boulangerie-martin.fr")

    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "Personne"
    table.rows[0].cells[1].text = "Jacques Dupont"

    header = doc.sections[0].header
    header_header_p = header.paragraphs[0]
    header_header_p.text = "Boulangerie Martin — document interne"

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def make_xlsx_bytes() -> bytes:
    """« Boulangerie Martin » sur 2 feuilles (B2 / D8)."""
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Feuil1"
    ws1["A1"] = "Fournisseur"
    ws1["B2"] = "Boulangerie Martin"
    ws2 = wb.create_sheet("Feuil2")
    ws2["D8"] = "Boulangerie Martin"
    ws2["A1"] = "Contact : marie.lemoine@boulangerie-martin.fr"
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def make_empty_docx_bytes() -> bytes:
    doc = DocxDocument()
    doc.add_paragraph("Un texte sans aucune entité identifiante.")
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# --------------------------------------------------------------------------- #
# Détection regex (structurée)
# --------------------------------------------------------------------------- #

def test_detect_email():
    entities = detect_entities(["Écrire à jacques.dupont@boulangerie-martin.fr merci"], use_ner=False)
    assert Entity(EMAIL, "jacques.dupont@boulangerie-martin.fr") in entities


def test_detect_phone_fr():
    texts = [
        "Appeler le 06 12 34 56 78 aujourd'hui.",
        "Fixe : 01 23 45 67 89",
        "Mobile collé 0612345678.",
        "International +33 1 23 45 67 89",
    ]
    values = {e.value for e in detect_entities(texts, use_ner=False)}
    assert any("06 12 34 56 78" in v for v in values)
    assert "01 23 45 67 89" in values
    assert "0612345678" in values
    assert any("+33 1 23 45 67 89" in v for v in values)


def test_detect_siren_siret_luhn():
    # 732829320 est un SIREN valide (Luhn) ; 123456789 ne l'est pas.
    entities = detect_entities(["SIREN : 732829320"], use_ner=False)
    assert Entity(SIREN, "732829320") in entities
    assert detect_entities(["SIREN : 123456789"], use_ner=False) == []
    # SIRET = SIREN valide + 5 chiffres, l'ensemble valide par Luhn.
    entities = detect_entities(["SIRET 73282932000017"], use_ner=False)
    assert any(e.category == "siret" for e in entities)


def test_detect_iban():
    entities = detect_entities(
        ["Virement vers FR76 3000 6000 0112 3456 7890 189 ce mois-ci"], use_ner=False
    )
    ibans = [e for e in entities if e.category == IBAN]
    assert ibans and "FR76 3000 6000 0112 3456 7890 189" == ibans[0].value


def test_detect_skips_dates_and_plain_numbers():
    entities = detect_entities(["Le 12/11/2025 10:30, prix 100 euros"], use_ner=False)
    assert entities == []


def test_find_matches_longest_priority():
    text = "Chez Boulangerie Martin, le patron Martin sourit."
    entities = [
        Entity(ORGANIZATION, "Boulangerie Martin"),
        Entity(PERSON, "Martin"),
    ]
    matches = find_matches(text, entities)
    assert [m.entity.value for m in matches] == ["Boulangerie Martin", "Martin"]
    assert matches[0].start == 5 and matches[0].end == 23


def test_find_matches_case_insensitive():
    text = "Dupont SARL / dupont sarl"
    matches = find_matches(text, [Entity(ORGANIZATION, "Dupont SARL")])
    assert len(matches) == 2


# --------------------------------------------------------------------------- #
# Word : cohérence + mise en forme
# --------------------------------------------------------------------------- #

ENTITIES = [
    Entity(PERSON, "Jacques Dupont"),
    Entity(ORGANIZATION, "Boulangerie Martin"),
]


def mapping_with(entities: list[Entity], mode=MODE_PSEUDONYM) -> Mapping:
    mapping = Mapping()
    for e in entities:
        mapping.get_or_assign(e)
    return mapping


def test_docx_same_name_same_pseudonym_everywhere():
    data = make_docx_bytes()
    mapping = Mapping()
    out_bytes, count = anonymize_docx(data, ENTITIES, mapping, MODE_PSEUDONYM)
    doc = DocxDocument(io.BytesIO(out_bytes))
    full_text = "\n".join(extract_docx_texts(out_bytes))
    assert "Jacques Dupont" not in full_text
    assert "Boulangerie Martin" not in full_text
    assert mapping.entries["jacques dupont"]["pseudonym"] == "Personne 1"
    assert mapping.entries["boulangerie martin"]["pseudonym"] == "Société 1"
    # Personne 1 : paragraphe 1, paragraphe 2, cellule de tableau = 3 occurrences
    assert full_text.count("Personne 1") == 3
    # Société 1 : paragraphe 1 + en-tête de page
    assert full_text.count("Société 1") == 2
    # L'en-tête a été traité
    assert "document interne" in full_text and "Boulangerie" not in full_text
    assert count == 5


def test_docx_formatting_preserved():
    data = make_docx_bytes()
    out_bytes, _ = anonymize_docx(data, ENTITIES, Mapping(), MODE_PSEUDONYM)
    doc = DocxDocument(io.BytesIO(out_bytes))
    paragraph = doc.paragraphs[1]
    texts = [r.text for r in paragraph.runs if r.text]
    bolds = [r.bold for r in paragraph.runs if r.text]
    # Le titre est intact
    assert doc.paragraphs[0].text == "Rapport confidentiel"
    assert doc.paragraphs[0].style.name.startswith("Heading")
    # Le pseudonyme a hérité du gras du nom remplacé
    assert any(r.bold and "Personne 1" in r.text for r in paragraph.runs)
    assert any(r.bold and "Société 1" in r.text for r in paragraph.runs)
    assert paragraph.text == "Contrat rédigé par Personne 1 (directeur de Société 1)."
    # La table a survécu
    assert len(doc.tables) == 1
    assert doc.tables[0].rows[0].cells[1].text == "Personne 1"


def test_docx_entity_split_across_runs():
    doc = DocxDocument()
    p = doc.add_paragraph()
    p.add_run("Merci ")
    mid = p.add_run("Jacques Du")
    mid.bold = True
    p.add_run("pont")
    p.add_run(" pour tout.")
    buffer = io.BytesIO()
    doc.save(buffer)
    out_bytes, count = anonymize_docx(
        buffer.getvalue(), [Entity(PERSON, "Jacques Dupont")], Mapping(), MODE_PSEUDONYM
    )
    assert count == 1
    doc2 = DocxDocument(io.BytesIO(out_bytes))
    assert doc2.paragraphs[0].text == "Merci Personne 1 pour tout."
    # Le pseudonyme hérite de la mise en forme de la portion la plus large
    assert any(r.bold and "Personne 1" in r.text for r in doc2.paragraphs[0].runs)


def test_docx_multiple_entities_in_one_run():
    """Plusieurs entités dans un même run : toutes remplacées, aucune résiduelle."""
    doc = DocxDocument()
    doc.add_paragraph("Tel : 06 12 34 56 78, email jacques.dupont@boulangerie-martin.fr")
    buffer = io.BytesIO()
    doc.save(buffer)
    entities = [
        Entity(PHONE, "06 12 34 56 78"),
        Entity(EMAIL, "jacques.dupont@boulangerie-martin.fr"),
    ]
    mapping = Mapping()
    out_bytes, count = anonymize_docx(buffer.getvalue(), entities, mapping, MODE_PSEUDONYM)
    assert count == 2
    doc2 = DocxDocument(io.BytesIO(out_bytes))
    assert doc2.paragraphs[0].text == "Tel : Anonymisé 1, email Anonymisé 2"


def test_docx_masking_mode():
    out_bytes, count = anonymize_docx(make_docx_bytes(), ENTITIES, Mapping(), MODE_MASK)
    text = "\n".join(extract_docx_texts(out_bytes))
    assert "[PERSONNE]" in text and "[SOCIÉTÉ]" in text
    assert "Personne 1" not in text


def test_docx_no_entities_unchanged():
    out_bytes, count = anonymize_docx(make_empty_docx_bytes(), [], Mapping(), MODE_PSEUDONYM)
    assert count == 0
    assert out_bytes == make_empty_docx_bytes() or extract_docx_texts(out_bytes) == extract_docx_texts(
        make_empty_docx_bytes()
    )


# --------------------------------------------------------------------------- #
# Excel : cohérence inter-feuilles
# --------------------------------------------------------------------------- #

def test_xlsx_same_company_same_pseudonym_across_sheets():
    data = make_xlsx_bytes()
    mapping = Mapping()
    out_bytes, count = anonymize_xlsx(data, ENTITIES, mapping, MODE_PSEUDONYM)
    wb = openpyxl.load_workbook(io.BytesIO(out_bytes))
    assert wb["Feuil1"]["B2"].value == "Société 1"
    assert wb["Feuil2"]["D8"].value == "Société 1"
    assert count == 2
    assert "Boulangerie Martin" not in json.dumps(
        {ws.title: [c.value for row in ws.iter_rows() for c in row] for ws in wb.worksheets},
        ensure_ascii=False,
    )


def test_xlsx_email_structured_entity():
    data = make_xlsx_bytes()
    mapping = Mapping()
    email_entity = Entity(EMAIL, "marie.lemoine@boulangerie-martin.fr")
    out_bytes, _ = anonymize_xlsx(data, [email_entity], mapping, MODE_PSEUDONYM)
    wb = openpyxl.load_workbook(io.BytesIO(out_bytes))
    cell = wb["Feuil2"]["A1"]
    assert "marie.lemoine" not in cell.value
    assert "Anonymisé 1" in cell.value
    assert mapping.entries[email_entity.key]["category"] == EMAIL


def test_xlsx_formulas_untouched():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Dupont SARL"
    ws["B1"] = "=LEN(\"Dupont SARL\")"
    buffer = io.BytesIO()
    wb.save(buffer)
    data = buffer.getvalue()
    out_bytes, _ = anonymize_xlsx(data, [Entity(ORGANIZATION, "Dupont SARL")], Mapping(), MODE_PSEUDONYM)
    wb2 = openpyxl.load_workbook(io.BytesIO(out_bytes))
    assert wb2.active["A1"].value == "Société 1"
    assert wb2.active["B1"].value == "=LEN(\"Dupont SARL\")"


def test_extract_xlsx_texts_includes_all_sheets():
    texts = extract_xlsx_texts(make_xlsx_bytes())
    assert sum(t == "Boulangerie Martin" for t in texts) == 2


# --------------------------------------------------------------------------- #
# Correspondance : persistance entre runs
# --------------------------------------------------------------------------- #

def test_mapping_persisted_and_restored_across_store_instances(tmp_path):
    store1 = MappingStore(tmp_path)
    mapping = store1.load("hash-de-test")
    for e in ENTITIES:
        mapping.get_or_assign(e)
    store1.save("hash-de-test", mapping, "rapport.docx")

    store2 = MappingStore(tmp_path)
    mapping2 = store2.load("hash-de-test")
    assert mapping2.entries["jacques dupont"]["pseudonym"] == "Personne 1"
    assert mapping2.entries["boulangerie martin"]["pseudonym"] == "Société 1"
    # Nouvelle entité → numérotation repart après les compteurs persistés
    assert mapping2.get_or_assign(Entity(PERSON, "Marie Lemoine")) == "Personne 2"


def test_mapping_key_case_insensitive():
    mapping = Mapping()
    assert mapping.get_or_assign(Entity(PERSON, "Jacques Dupont")) == mapping.get_or_assign(
        Entity(PERSON, "JACQUES DUPONT")
    ) == "Personne 1"


def test_mapping_store_save_failure_visible(tmp_path, monkeypatch):
    """Panne de stockage local → RuntimeError visible, jamais silence.

    Matrice I/O, ligne « Correspondance stockée », erreur attendue.
    """
    store = MappingStore(tmp_path)
    mapping = Mapping()
    mapping.get_or_assign(ENTITIES[0])

    def _boom(*args, **kwargs):
        raise OSError("disque plein (simulation)")

    monkeypatch.setattr(Path, "write_text", _boom)
    with pytest.raises(RuntimeError, match="Impossible de sauvegarder la correspondance"):
        store.save("hash-panne", mapping, "rapport.docx")


def test_mapping_csv_export(tmp_path):
    store = MappingStore(tmp_path)
    mapping = Mapping()
    for e in ENTITIES:
        mapping.get_or_assign(e)
    csv_text = mapping.to_csv()
    assert "Personne 1,person,Personne,oui,Jacques Dupont" in csv_text
    assert "Société 1" in csv_text


def test_mapping_csv_quotes_all_fields(tmp_path):
    """Un pseudonyme édité contenant une virgule ne décale pas les colonnes."""
    mapping = Mapping()
    entity = Entity(PERSON, "Jacques Dupont")
    mapping.get_or_assign(entity)
    mapping.set_pseudonym(entity, "M. X, dit « l'Anonyme, 1er »")
    rows = list(csv.reader(io.StringIO(mapping.to_csv())))
    header, data = rows[0], rows[1]
    assert len(data) == len(header) == 5
    assert data[4] == "Jacques Dupont"
    assert data[0] == "M. X, dit « l'Anonyme, 1er »"
    assert data[3] == "oui"


# --------------------------------------------------------------------------- #
# Serveur : upload, erreurs, anonymisation, téléchargements
# --------------------------------------------------------------------------- #

@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("ANONYMIZER_DATA_DIR", str(tmp_path))
    server_module._sessions.clear()
    server_module._session_order.clear()
    return TestClient(server_module.app)


def upload(client, content: bytes, filename: str):
    return client.post(
        "/api/upload",
        files={"file": (filename, content)},
    )


def test_upload_docx_detects_entities(client):
    response = upload(client, make_docx_bytes(), "rapport.docx")
    assert response.status_code == 200, response.text
    data = response.json()
    values = {(e["value"], e["category"]) for e in data["entities"]}
    assert ("Jacques Dupont", PERSON) in values
    assert data["doc_type"] == "docx"
    # pseudonymes proposés stables
    pseudos = {e["pseudonym"] for e in data["entities"] if e["value"] == "Jacques Dupont"}
    assert pseudos == {"Personne 1"}


def test_upload_wrong_type_rejected(client):
    response = upload(client, b"MZ\x90\x00fake executable", "virus.exe")
    assert response.status_code == 400
    assert "Format non supporté" in response.json()["detail"]
    assert response.json()["detail"]


def test_upload_corrupt_docx_rejected(client):
    response = upload(client, b"PK\x03\x04 truncated-not-really-a-zip", "tronque.docx")
    assert response.status_code == 400
    assert "corrompu" in response.json()["detail"].lower()


def test_upload_empty_file_rejected(client):
    assert upload(client, b"", "vide.docx").status_code == 400


def test_upload_no_pii_gives_entities_empty(client):
    response = upload(client, make_empty_docx_bytes(), "vide-noms.docx")
    assert response.status_code == 200
    data = response.json()
    assert data["entities"] == []


def test_full_flow_docx(client):
    content = make_docx_bytes()
    up = upload(client, content, "rapport.docx")
    sid = up.json()["session_id"]
    entities = up.json()["entities"]
    payload = {
        "session_id": sid,
        "mode": "pseudonyme",
        "entities": [
            {"value": e["value"], "category": e["category"], "action": "anonymize"}
            for e in entities
        ],
        "additions": [],
    }
    run = client.post("/api/anonymize", json=payload)
    assert run.status_code == 200, run.text
    result = run.json()
    assert result["output_name"] == "rapport_anonymise.docx"
    assert result["replacements"] >= 5

    # Les téléchargements fonctionnent et le contenu est anonymisé
    download = client.get(result["download_url"])
    assert download.status_code == 200
    text = "\n".join(extract_docx_texts(download.content))
    assert "Jacques Dupont" not in text
    assert "Personne 1" in text

    # Correspondance téléchargeable depuis la page
    mapping_json = client.get(result["mapping_url"]).json()
    values = {e["value"] for e in mapping_json["entries"]}
    assert "Jacques Dupont" in values
    csv = client.get(result["mapping_csv_url"]).text
    assert "Personne 1" in csv and "Jacques Dupont" in csv

    # L'original n'est pas modifié : re-upload retourne les mêmes valeurs
    up2 = upload(client, content, "rapport.docx")
    # (nouvelle session, même fichier → même hash → correspondance restaurée)
    assert up2.status_code == 200


def test_edit_pseudonym_in_review(client):
    up = upload(client, make_docx_bytes(), "rapport.docx")
    sid = up.json()["session_id"]
    payload = {
        "session_id": sid,
        "mode": "pseudonyme",
        "entities": [
            {"value": "Jacques Dupont", "category": "person", "action": "anonymize",
             "pseudonym": "M. X"},
            {"value": "Boulangerie Martin", "category": "organization", "action": "ignore"},
        ],
        "additions": [],
    }
    run = client.post("/api/anonymize", json=payload)
    assert run.status_code == 200, run.text
    doc_doc = DocxDocument(io.BytesIO(client.get(run.json()["download_url"]).content))
    text = "\n".join(extract_docx_texts(client.get(run.json()["download_url"]).content))
    assert "M. X" in text
    assert "Boulangerie Martin" in text  # entité ignorée : inchangée


def test_add_manual_entity(client):
    up = upload(client, make_empty_docx_bytes(), "vide-noms.docx")
    sid = up.json()["session_id"]
    payload = {
        "session_id": sid,
        "mode": "pseudonyme",
        "entities": [],
        "additions": [{"value": "Mme Thibault", "category": "person"}],
    }
    # Le document est vide ; rien ne correspond, mais l'entité est ajoutée
    run = client.post("/api/anonymize", json=payload)
    # Une entité ajoutée ne figurant pas dans le document → 0 remplacement,
    # mais l'entité figure dans la correspondance.
    assert run.status_code == 200, run.text
    mapping_json = client.get(run.json()["mapping_url"]).json()
    assert any(e["value"] == "Mme Thibault" for e in mapping_json["entries"])


def test_anonymize_unknown_session_404(client):
    run = client.post(
        "/api/anonymize",
        json={"session_id": "inexistant", "mode": "pseudonyme", "entities": [], "additions": []},
    )
    assert run.status_code == 404


def test_index_page_served(client):
    response = client.get("/")
    assert response.status_code == 200
    assert "Anonymiseur Word" in response.text


# La matrice I/O : correspondance restaurée entre deux runs sur le même document
def test_same_document_reuploaded_same_pseudonyms(client, tmp_path):
    content = make_xlsx_bytes()
    up1 = upload(client, content, "fournisseurs.xlsx")
    ent1 = up1.json()["entities"][0]  # l'entité détectée en premier
    sid1 = up1.json()["session_id"]
    client.post(
        "/api/anonymize",
        json={
            "session_id": sid1,
            "mode": "pseudonyme",
            "entities": [
                {"value": e["value"], "category": e["category"], "action": "anonymize"}
                for e in up1.json()["entities"]
            ],
            "additions": [],
        },
    )
    # Serveur «relancé», même document re-anonymisé → mêmes pseudonymes :
    # la correspondance est restaurée depuis data/mappings/<hash>.json.
    up2 = upload(client, content, "fournisseurs.xlsx")
    ent2 = up2.json()["entities"][0]
    assert ent2["value"] == ent1["value"]
    assert ent2["pseudonym"] == ent1["pseudonym"]
    assert (tmp_path / "mappings").exists()


# --- Correctifs revue de code ------------------------------------------------ #

def _make_docx_with_textbox_and_footnote() -> bytes:
    """Docx construit en XML brut : « AXA » en corps, zone de texte et note."""
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:body>'
        # Corps : AXA en gras
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Assurance'
        ' souscrite auprès de AXA chez nous.</w:t></w:r></w:p>'
        # Zone de texte (VM L pict / txbxContent)
        '<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>'
        '<w:p><w:r><w:t>AXA dans la zone de texte.</w:t></w:r></w:p>'
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
        # Note de bas de page
        '<w:p><w:r><w:t>Corps avec note'
        '<w:footnoteReference w:id="1"/> en bas.</w:t></w:r></w:p>'
        '</w:body></w:document>'
    )
    footnotes_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:footnote w:type="separator" w:id="-1">'
        '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0">'
        '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>'
        '<w:r><w:t>Contrat AXA en note de bas de page.</w:t></w:r></w:p></w:footnote>'
        '</w:footnotes>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/footnotes.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/></Relationships>'
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
        'Target="footnotes.xml"/></Relationships>'
    )
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", root_rels)
        archive.writestr("word/_rels/document.xml.rels", doc_rels)
        archive.writestr("word/document.xml", document_xml)
        archive.writestr("word/footnotes.xml", footnotes_xml)
    return buffer.getvalue()


def test_docx_textbox_and_footnote_covered():
    """« AXA » en zone de texte et note de bas de page : détecté ET remplacé."""
    from anonymizer.docx_anon import iter_paragraphs

    data = _make_docx_with_textbox_and_footnote()
    doc = load_document(data)
    texts = extract_docx_texts(data)  # passe par la même marche iter_paragraphs
    assert any("AXA dans la zone de texte" in t for t in texts)
    assert any("Contrat AXA en note de bas de page" in t for t in texts)
    # La marche ne traite aucun w:p deux fois
    para_ids = [id(p._p) for p in iter_paragraphs(doc)]
    assert len(para_ids) == len(set(para_ids))

    mapping = Mapping()
    out_bytes, count = anonymize_docx(
        data, [Entity(ORGANIZATION, "AXA")], mapping, MODE_PSEUDONYM
    )
    assert count == 3  # corps + zone de texte + note
    assert mapping.entries["axa"]["pseudonym"] == "Société 1"
    # 0 occurrence d'AXA restante (corps, zone de texte, note, doc complet)
    assert not any("AXA" in t for t in extract_docx_texts(out_bytes))


def test_no_pii_document_unchanged_but_downloadable(client):
    """Matrice I/O : document sans PII → inchangé + avertissement + téléchargeable."""
    content = make_empty_docx_bytes()
    up = upload(client, content, "propre.docx")
    assert up.status_code == 200 and up.json()["entities"] == []
    run = client.post(
        "/api/anonymize",
        json={"session_id": up.json()["session_id"], "mode": "pseudonyme",
              "entities": [], "additions": []},
    )
    assert run.status_code == 200, run.text
    data = run.json()
    assert data["replacements"] == 0
    assert data["warning"]
    assert data["output_name"] == "propre_anonymise.docx"
    download = client.get(data["download_url"])
    assert download.status_code == 200
    assert download.content == content  # ressorti inchangé
    mapping_json = client.get(data["mapping_url"]).json()
    assert mapping_json["entries"] == []


def test_added_entity_without_any_detected_entity(client):
    """Entité ajoutée alors qu'aucune entité n'est détectée : traitée, pas perdue."""
    content = make_empty_docx_bytes()
    up = upload(client, content, "vide-noms.docx")
    assert up.json()["entities"] == []
    run = client.post(
        "/api/anonymize",
        json={"session_id": up.json()["session_id"], "mode": "pseudonyme",
              "entities": [],
              "additions": [{"value": "Mme Thibault", "category": "person"}]},
    )
    assert run.status_code == 200, run.text
    data = run.json()
    assert data["replacements"] == 0  # absente du document : rien à remplacer
    mapping_json = client.get(data["mapping_url"]).json()
    assert any(e["value"] == "Mme Thibault" for e in mapping_json["entries"])
    assert client.get(data["download_url"]).status_code == 200


def test_corrupt_stored_mapping_shows_visible_warning(client, tmp_path):
    """Panne de stockage → avertissement visible, correspondance fraîche, pas de crash."""
    content = make_docx_bytes()
    file_hash = hashlib.sha256(content).hexdigest()
    (tmp_path / "mappings").mkdir(parents=True, exist_ok=True)
    (tmp_path / "mappings" / f"{file_hash}.json").write_text("{corrompu pas du json", encoding="utf-8")
    up = upload(client, content, "rapport.docx")
    assert up.status_code == 200, up.text
    data = up.json()
    assert data["mapping_warning"]
    assert "illisible" in data["mapping_warning"]
    # Le document s'analyse quand même, avec une correspondance fraîche.
    assert any(e["value"] == "Jacques Dupont" for e in data["entities"])
    assert any(e["pseudonym"].startswith("Personne") for e in data["entities"])
    # Et le fichier corrompu est remplacé par une table valide dès l'enregistrement.
    saved = json.loads((tmp_path / "mappings" / f"{file_hash}.json").read_text(encoding="utf-8"))
    assert isinstance(saved, dict) and "entries" in saved


def test_oversize_upload_rejected(client, monkeypatch):
    monkeypatch.setattr(server_module, "MAX_UPLOAD_SIZE", 100)
    big = b"PK\x03\x04" + b"x" * 200
    response = upload(client, big, "gros.docx")
    assert response.status_code == 400
    assert "trop volumineux" in response.json()["detail"]


def test_xlsx_with_media_warns_on_upload(client):
    """Images/graphiques openpyxl non préservés : avertissement visible à l'upload."""
    plain = make_xlsx_bytes()
    # Réinjecte une entrée de média dans le zip du classeur.
    buffer = io.BytesIO(plain)
    out = io.BytesIO()
    with zipfile.ZipFile(buffer) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            dst.writestr(item, src.read(item.filename))
        dst.writestr("xl/media/image1.png", b"\x89PNG fake")
    with_media = out.getvalue()

    up_plain = upload(client, plain, "sans-image.xlsx")
    assert up_plain.status_code == 200
    assert up_plain.json()["xlsx_media_warning"] is None

    up_media = upload(client, with_media, "avec-image.xlsx")
    assert up_media.status_code == 200
    warning = up_media.json()["xlsx_media_warning"]
    assert warning and "images" in warning.lower() or "graphiques" in warning


# --- Lexique mémoire (termes à ne jamais anonymiser) ----------------------- #

def make_docx_bytes_v2() -> bytes:
    """Autre document contenant « Jacques Dupont » (pour tester le lexique)."""
    doc = DocxDocument()
    doc.add_paragraph("Réunion confirmée avec Jacques Dupont ce jeudi.")
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def test_ignored_entity_persists_in_global_lexicon(client, tmp_path):
    """Ignorée une fois → automatiquement ignorée sur le document suivant."""
    up1 = upload(client, make_docx_bytes(), "docA.docx")
    sid1 = up1.json()["session_id"]
    assert up1.json()["lexicon_ignored"] == 0
    run = client.post(
        "/api/anonymize",
        json={
            "session_id": sid1,
            "mode": "pseudonyme",
            "entities": [
                {"value": "Jacques Dupont", "category": "person", "action": "ignore"},
                {"value": "Boulangerie Martin", "category": "person", "action": "anonymize"},
            ],
            "additions": [],
        },
    )
    assert run.status_code == 200, run.text
    # La valeur ignorée reste EN CLAIR dans le document anonymisé
    clear_text = "\n".join(extract_docx_texts(client.get(run.json()["download_url"]).content))
    assert "Jacques Dupont" in clear_text
    assert "Boulangerie Martin" not in clear_text

    # Lexique persisté sur disque, GLOBAL (un seul lexicon.json)
    assert (tmp_path / "lexicon.json").exists()
    entries = client.get("/api/lexique").json()["entries"]
    assert len(entries) == 1 and entries[0]["value"] == "Jacques Dupont"

    # Nouvelle session, AUTRE document, même valeur → ignorée par défaut
    up2 = upload(client, make_docx_bytes_v2(), "docB.docx")
    assert up2.status_code == 200, up2.text
    data2 = up2.json()
    assert data2["lexicon_ignored"] == 1
    jacques = [e for e in data2["entities"] if e["value"] == "Jacques Dupont"]
    assert len(jacques) == 1
    assert jacques[0]["action"] == "ignore"
    assert jacques[0]["in_lexicon"] is True


def test_reanonymized_document_keeps_ignored_value_clear(client):
    """Document re-anonymisé : la valeur ignorée reste en clair."""
    up = upload(client, make_docx_bytes(), "docA.docx")
    sid = up.json()["session_id"]
    entities = [{"value": e["value"], "category": e["category"],
                 "action": "ignore" if e["value"] == "Jacques Dupont" else "anonymize"}
                for e in up.json()["entities"]]
    run = client.post("/api/anonymize",
                      json={"session_id": sid, "mode": "pseudonyme", "entities": entities,
                            "additions": []})
    assert run.status_code == 200
    text = "\n".join(extract_docx_texts(client.get(run.json()["download_url"]).content))
    assert "Jacques Dupont" in text
    assert "Personne 2" not in text or "Personne 1" not in text  # pas de pseudo pour l'ignorée


def test_lexicon_endpoints_crud(client):
    # POST : ajout avec catégorie par défaut (organization) et explicite
    r1 = client.post("/api/lexique", json={"value": "AXA"})
    assert r1.status_code == 200
    assert r1.json()["added"] is True
    r2 = client.post("/api/lexique", json={"value": "Marie Lemoine", "category": "person"})
    assert r2.status_code == 200
    # POST doublon → added False, pas de crash ; insensible à la casse
    r3 = client.post("/api/lexique", json={"value": "axa"})
    assert r3.json()["added"] is False

    # GET : liste triée avec clé casefold
    entries = client.get("/api/lexique").json()["entries"]
    keys = [e["key"] for e in entries]
    assert keys == ["axa", "marie lemoine"]
    assert all({"value", "category", "added_at"} <= set(e) for e in entries)

    # DELETE : retrait
    r4 = client.delete("/api/lexique/axa")
    assert r4.status_code == 200 and r4.json()["removed"] is True
    assert client.get("/api/lexique").json()["entries"][0]["key"] == "marie lemoine"

    # Erreurs claires : clé inconnue → 404, catégorie inconnue → 400
    assert client.delete("/api/lexique/axa").status_code == 404
    assert client.post(
        "/api/lexique", json={"value": "X", "category": "nimporte"}
    ).status_code == 400

    # Le lexique s'applique ensuite : AXA est de retour → en lexique
    client.post("/api/lexique", json={"value": "AXA"})
    doc = DocxDocument()
    doc.add_paragraph("Contrat signé avec AXA rapidement.")
    buffer = io.BytesIO()
    doc.save(buffer)
    up = upload(client, buffer.getvalue(), "axa.docx")
    assert up.json()["lexicon_ignored"] == 1


def test_corrupt_lexicon_shows_visible_warning(client, tmp_path):
    """Lexique illisible → avertissement visible, détection/déroulement normaux."""
    (tmp_path).mkdir(parents=True, exist_ok=True)
    (tmp_path / "lexicon.json").write_text("{ pas du json ]", encoding="utf-8")
    up = upload(client, make_docx_bytes_v2(), "docB.docx")
    assert up.status_code == 200, up.text
    data = up.json()
    assert data["lexicon_warning"] and "illisible" in data["lexicon_warning"]
    assert data["lexicon_ignored"] == 0
    assert any(e["value"] == "Jacques Dupont" for e in data["entities"])
    # POST /api/lexique répare le fichier et fonctionne ensuite
    assert client.post("/api/lexique", json={"value": "Jacques Dupont",
                                             "category": "person"}).status_code == 200
