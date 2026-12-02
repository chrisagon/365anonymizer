# -*- coding: utf-8 -*-
"""Serveur FastAPI local : upload → détection → revue/édition → anonymisation.

Tout le traitement reste sur la machine : aucun contenu de document ni table
de correspondance ne quitte l'ordinateur. Lancement :

    uv run uvicorn src.anonymizer.server:app  (http://localhost:8000)
"""
from __future__ import annotations

import hashlib
import json
import threading
import uuid
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel, Field

from . import detect as _detect
from . import docx_anon, xlsx_anon
from .detect import CATEGORIES, Entity, CATEGORY_LABELS, ORGANIZATION, detect_entities
from .lexicon import LexiconStore
from .mapping import (
    MODE_MASK,
    MODE_PSEUDONYM,
    Mapping,
    MappingStore,
    get_data_dir,
)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
WEB_DIR = PROJECT_ROOT / "web"

ALLOWED_SUFFIXES = {".docx": "docx", ".xlsx": "xlsx"}
MAX_UPLOAD_SIZE = 200 * 1024 * 1024  # 200 Mo
MAX_SESSIONS = 100

app = FastAPI(title="Anonymiseur Word/Excel", docs_url=None, redoc_url=None)

_store_lock = threading.Lock()
_sessions: dict[str, dict] = {}
_session_order: list[str] = []


def _store() -> MappingStore:
    """Une nouvelle instance par appel pointe vers le même répertoire : ok."""
    return MappingStore(get_data_dir())


def _lexicon() -> LexiconStore:
    return LexiconStore(get_data_dir())


def _lexicon_keys() -> tuple[set[str], str | None]:
    """Clés du lexique global ; None si le lexique est illisible (warning)."""
    try:
        return {entry["key"] for entry in _lexicon().all_entries()}, None
    except RuntimeError as exc:
        return set(), str(exc)


def _register_session(session: dict) -> str:
    with _store_lock:
        session_id = uuid.uuid4().hex[:12]
        _sessions[session_id] = session
        _session_order.append(session_id)
        while len(_session_order) > MAX_SESSIONS:
            old = _session_order.pop(0)
            _sessions.pop(old, None)
    return session_id


def get_session(session_id: str) -> dict:
    session = _sessions.get(session_id)
    if session is None:
        raise HTTPException(status_code=404, detail="Session inconnue ou expirée — rechargez un document.")
    return session


# --------------------------------------------------------------------------- #
# Pages
# --------------------------------------------------------------------------- #

@app.get("/")
def index() -> FileResponse:
    index_path = WEB_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=500, detail="Interface introuvable (web/index.html).")
    return FileResponse(index_path)


# --------------------------------------------------------------------------- #
# Upload + détection
# --------------------------------------------------------------------------- #

@app.post("/api/upload")
async def upload(file: UploadFile = File(...)) -> dict:
    if not file.filename:
        raise HTTPException(status_code=400, detail="Nom de fichier manquant.")
    file_bytes = await file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="Fichier vide — rien à anonymiser.")
    if len(file_bytes) > MAX_UPLOAD_SIZE:
        raise HTTPException(
            status_code=400,
            detail=(f"Fichier trop volumineux ({len(file_bytes) // (1024 * 1024)} Mo) : "
                    f"la limite est de {MAX_UPLOAD_SIZE // (1024 * 1024)} Mo."),
        )

    name = (file.filename or "").strip()
    ext = Path(name).suffix.lower()

    if ext not in ALLOWED_SUFFIXES:
        raise HTTPException(
            status_code=400,
            detail=f"Format non supporté : «{ext or 'aucune extension'} ». Seuls .docx et .xlsx sont acceptés.",
        )
    kind = ALLOWED_SUFFIXES[ext]

    # Rejet rapide des fichiers qui ne sont même pas des zip (docx/xlsx = PK).
    if len(file_bytes) < 4 or file_bytes[:2] != b"PK":
        raise HTTPException(
            status_code=400,
            detail="Fichier corrompu ou ce n'est pas un document Word/Excel (signature attendue absente).",
        )

    xlsx_media_warning = None
    if kind == "xlsx" and xlsx_anon.has_media_or_charts(file_bytes):
        # openpyxl ne préserve pas images/graphiques au load+save : avertissement
        # visible plutôt que perte de données silencieuse.
        xlsx_media_warning = (
            "Ce classeur contient des images ou graphiques : ils seront perdus "
            "dans la copie anonymisée (les données des cellules sont conservées)."
        )

    try:
        if kind == "docx":
            texts = docx_anon.extract_docx_texts(file_bytes)
        else:
            texts = xlsx_anon.extract_xlsx_texts(file_bytes)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Fichier corrompu ou illisible ({ext}) : {exc.__class__.__name__}.",
        ) from exc

    file_hash = hashlib.sha256(file_bytes).hexdigest()
    entities = detect_entities(texts)

    # Restauration de la correspondance entre deux runs sur le même document :
    # les pseudonymes déjà attribués pour ce fichier sont réutilisés. Une
    # correspondance stockée illisible → avertissement visible, redémarrage à
    # blanc (jamais de pseudonymes instables en silence).
    mapping_warning = None
    try:
        mapping: Mapping = _store().load(file_hash)
    except RuntimeError as exc:
        mapping_warning = str(exc)
        mapping = Mapping()

    # Lexique mémoire global : les entités déjà ignorées par l'utilisateur
    # sont automatiquement décochées sur TOUS les documents.
    lexicon_keys, lexicon_warning = _lexicon_keys()
    entity_items: list[dict] = []
    lexicon_ignored = 0
    for entity in entities:
        suggested = mapping.get_or_assign(entity)
        in_lexicon = entity.key in lexicon_keys
        if in_lexicon:
            lexicon_ignored += 1
        entity_items.append(
            {
                "value": entity.value,
                "category": entity.category,
                "label": CATEGORY_LABELS.get(entity.category, entity.category),
                "pseudonym": suggested,
                "key": entity.key,
                "action": "ignore" if in_lexicon else "anonymize",
                "in_lexicon": in_lexicon,
            }
        )
    _store().save(file_hash, mapping, name)

    session = {
        "file_name": name,
        "file_hash": file_hash,
        "kind": kind,
        "content": file_bytes,
        "entities": entity_items,
        "mapping": mapping,
        "mapping_warning": mapping_warning,
        "xlsx_media_warning": xlsx_media_warning,
    }
    session_id = _register_session(session)

    return {
        "session_id": session_id,
        "file_name": name,
        "doc_type": kind,
        "entities": entity_items,
        "nlp_status": _detect.ner_status,
        "mapping_warning": mapping_warning,
        "lexicon_warning": lexicon_warning,
        "lexicon_ignored": lexicon_ignored,
        "xlsx_media_warning": xlsx_media_warning,
        "mapping_restored": len(mapping.entries) > len(entity_items),
    }


# --------------------------------------------------------------------------- #
# Application de l'anonymisation
# --------------------------------------------------------------------------- #

class EntityAction(BaseModel):
    value: str = Field(min_length=1)
    category: str = Field(min_length=1)
    action: str = Field(default="anonymize")  # anonymize | ignore
    pseudonym: str | None = None


class AdditionAction(BaseModel):
    value: str = Field(min_length=1)
    category: str = Field(min_length=1)


class AnonymizeRequest(BaseModel):
    session_id: str
    mode: str = MODE_PSEUDONYM
    entities: list[EntityAction] = Field(default_factory=list)
    additions: list[AdditionAction] = Field(default_factory=list)


def _entity_from_item(item: EntityAction) -> Entity:
    if item.category not in CATEGORIES:
        raise HTTPException(status_code=400, detail=f"Type d'entité inconnu : {item.category}")
    return Entity(category=item.category, value=item.value)


@app.post("/api/anonymize")
def anonymize(request: AnonymizeRequest) -> JSONResponse:
    if request.mode not in (MODE_PSEUDONYM, MODE_MASK):
        raise HTTPException(status_code=400, detail=f"Mode inconnu : {request.mode}")
    session = get_session(request.session_id)
    mapping: Mapping = session["mapping"]

    # Entités ajoutées manuellement dans la revue.
    existing_keys = {item["key"] for item in session["entities"]}
    for addition in request.additions:
        entity = _entity_from_item(EntityAction(value=addition.value, category=addition.category))
        if entity.key in existing_keys:
            continue
        session["entities"].append(
            {
                "value": entity.value,
                "category": entity.category,
                "label": CATEGORY_LABELS.get(entity.category, entity.category),
                "pseudonym": mapping.get_or_assign(entity),
                "key": entity.key,
                "action": "anonymize",
            }
        )
        existing_keys.add(entity.key)

    active: list[Entity] = []
    seen: set[str] = set()
    for item in request.entities:
        entity = _entity_from_item(item)
        if entity.key in seen:
            continue
        seen.add(entity.key)
        mapping.get_or_assign(entity)  # la correspondance recense tout
        if item.action == "anonymize":
            if item.pseudonym:
                mapping.set_pseudonym(entity, item.pseudonym)
            session_entities = {e["key"]: e for e in session["entities"]}
            entry = session_entities.get(entity.key)
            if entry is not None and item.pseudonym:
                entry["pseudonym"] = item.pseudonym
            if entry is not None:
                entry["action"] = "anonymize"
            active.append(entity)
        else:
            session_entities = {e["key"]: e for e in session["entities"]}
            entry = session_entities.get(entity.key)
            if entry is not None:
                entry["action"] = "ignore"
            try:
                mapping.entries[entity.key]["enabled"] = False
            except KeyError:
                pass
            # Mémoire globale : tout terme ignoré est automatiquement ignoré
            # sur les documents suivants (le lexique est une couche au-dessus
            # de la correspondance).
            try:
                _lexicon().add(entity)
            except RuntimeError as exc:
                raise HTTPException(status_code=500, detail=str(exc)) from exc

    # Matrice I/O « Document sans PII détectée » : avec un fichier en session
    # mais rien à anonymiser, le document ressort inchangé avec un avertissement
    # (la copie reste téléchargeable) — jamais d'impasse muette.
    response_warning: str | None = None
    mode = request.mode
    if not active and not request.additions:
        output = session["content"]  # ressorti inchangé
        count = 0
        response_warning = (
            "Aucune entité sélectionnée : le document est renvoyé inchangé. "
            "Vérifiez la liste des entités détectées ou ajoutez manuellement "
            "ce que la détection a manqué."
        )
    else:
        try:
            if session["kind"] == "docx":
                output, count = docx_anon.anonymize_docx(session["content"], active, mapping, mode)
            else:
                output, count = xlsx_anon.anonymize_xlsx(session["content"], active, mapping, mode)
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(
                status_code=500,
                detail=f"Erreur pendant l'anonymisation : {exc.__class__.__name__}.",
            ) from exc

    original_name = Path(session["file_name"])
    output_name = f"{original_name.stem}_anonymise{original_name.suffix}"
    session["output"] = output

    # Le rendu anonymisé est un nouveau fichier ; l'original n'est jamais
    # modifié. Copie locale dans data/out pour l'utilisateur.
    try:
        out_dir = get_data_dir() / "out"
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / output_name).write_bytes(output)
    except OSError:
        pass  # le téléchargement reste possible depuis la mémoire

    try:
        _store().save(session["file_hash"], mapping, session["file_name"])
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    changed = bool(active)
    session["entities"] = [
        {**item, "pseudonym": mapping.entries[item["key"]]["pseudonym"]}
        for item in session["entities"]
        if item["key"] in mapping.entries
    ]
    payload = {
        "session_id": request.session_id,
        "mode": mode,
        "output_name": output_name,
        "replacements": count,
        "entities": session["entities"],
        "changed": changed,
        "warning": response_warning,
        "xlsx_media_warning": session.get("xlsx_media_warning"),
        "download_url": f"/api/download/{request.session_id}",
        "mapping_url": f"/api/mapping/{request.session_id}?format=json",
        "mapping_csv_url": f"/api/mapping/{request.session_id}?format=csv",
    }
    return JSONResponse(payload)


# --------------------------------------------------------------------------- #
# Téléchargements
# --------------------------------------------------------------------------- #

_MEDIA_TYPES = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}


@app.get("/api/download/{session_id}")
def download(session_id: str) -> Response:
    session = get_session(session_id)
    name = Path(session["file_name"])
    output_name = f"{name.stem}_anonymise{name.suffix}"
    data = session.get("output") or _load_output(output_name)
    if data is None:
        raise HTTPException(status_code=404, detail="Document anonymisé introuvable — relancez l'anonymisation.")
    return _file_response(data, output_name, _MEDIA_TYPES.get(name.suffix, "application/octet-stream"))


def _load_output(output_name: str) -> bytes | None:
    path = get_data_dir() / "out" / output_name
    if path.exists():
        try:
            return path.read_bytes()
        except OSError:
            return None
    return None


@app.get("/api/mapping/{session_id}")
def mapping_download(session_id: str, format: str = "json") -> Response:
    session = get_session(session_id)
    mapping: Mapping = session["mapping"]
    stem = Path(session["file_name"]).stem
    if format == "csv":
        return _file_response(
            mapping.to_csv().encode("utf-8-sig"),
            f"correspondance_{stem}.csv",
            "text/csv; charset=utf-8",
        )
    payload = json.dumps(mapping.to_json(session["file_name"], session["file_hash"]), ensure_ascii=False, indent=2)
    return _file_response(payload.encode("utf-8"), f"correspondance_{stem}.json",
                          "application/json; charset=utf-8")


def _file_response(data: bytes, filename: str, media_type: str) -> Response:
    from urllib.parse import quote

    return Response(
        content=data,
        media_type=media_type,
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"
        },
    )


# --------------------------------------------------------------------------- #
# Lexique mémoire : termes à ne jamais anonymiser (global, tous documents)
# --------------------------------------------------------------------------- #

class LexiconAdd(BaseModel):
    value: str = Field(min_length=1)
    category: str = Field(default=ORGANIZATION)


@app.get("/api/lexique")
def lexicon_list() -> dict:
    try:
        return {"entries": _lexicon().all_entries()}
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/lexique")
def lexicon_add(payload: LexiconAdd) -> dict:
    if payload.category not in CATEGORIES:
        raise HTTPException(status_code=400, detail=f"Type d'entité inconnu : {payload.category}")
    try:
        added = _lexicon().add_value(payload.value.strip(), payload.category)
        entries = _lexicon().all_entries()
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return {"added": added, "entries": entries}


@app.delete("/api/lexique/{key}")
def lexicon_delete(key: str) -> dict:
    try:
        removed = _lexicon().remove(key)
        entries = _lexicon().all_entries()
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    if not removed:
        raise HTTPException(status_code=404, detail="Terme non trouvé dans le lexique.")
    return {"removed": True, "entries": entries}
