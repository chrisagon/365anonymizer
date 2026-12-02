# -*- coding: utf-8 -*-
"""Correspondance vrai ↔ pseudonyme, persistée localement par document.

- Un JSON par document (clé = hash SHA-256 du fichier), dans `data/mappings/`.
- Pseudonymes stables : même valeur → même pseudonyme, au sein d'un run et
  d'un run à l'autre, numérotés à l'ordre de première apparition.
- « Personne N » pour les noms de personnes, « Société N » pour les sociétés,
  « Anonymisé N » pour les PII structurées (email, téléphone, SIREN, SIRET,
  IBAN) — le libellé du type est conservé dans la table de correspondance.

Le stockage est local : jamais envoyé à un service externe.
"""
from __future__ import annotations

import csv
import datetime
import io
import json
import os
import threading
from pathlib import Path

from .detect import CATEGORY_LABELS, EMAIL, IBAN, ORGANIZATION, PERSON, PHONE, SIREN, SIRET, Entity

# Lock partagé entre toutes les instances de MappingStore.
_STORE_LOCK = threading.Lock()

COUNTER_PREFIX = {
    PERSON: "Personne",
    ORGANIZATION: "Société",
    EMAIL: "Anonymisé",
    PHONE: "Anonymisé",
    SIREN: "Anonymisé",
    SIRET: "Anonymisé",
    IBAN: "Anonymisé",
}

DEFAULT_MASK = {
    PERSON: "[PERSONNE]",
    ORGANIZATION: "[SOCIÉTÉ]",
    EMAIL: "[EMAIL]",
    PHONE: "[TÉLÉPHONE]",
    SIREN: "[SIREN]",
    SIRET: "[SIRET]",
    IBAN: "[IBAN]",
}

MODE_PSEUDONYM = "pseudonyme"
MODE_MASK = "masquage"


def get_data_dir() -> Path:
    """Répertoire de données local (gitignoré), surchargeable pour les tests."""
    override = os.environ.get("ANONYMIZER_DATA_DIR")
    if override:
        return Path(override)
    return Path(__file__).resolve().parents[2] / "data"


def _now() -> str:
    return datetime.datetime.now().isoformat(timespec="seconds")


class Mapping:
    """Table correspondent vrai ↔ pseudonyme pour un document."""

    def __init__(self) -> None:
        self.entries: dict[str, dict] = {}  # clé (valeur.casefold) -> entrée
        self.counters: dict[str, int] = {}  # préfixe -> dernier numéro attribué

    def get_or_assign(self, entity: Entity) -> str:
        key = entity.key
        entry = self.entries.get(key)
        if entry is None:
            prefix = COUNTER_PREFIX.get(entity.category, "Anonymisé")
            self.counters[prefix] = self.counters.get(prefix, 0) + 1
            pseudonym = f"{prefix} {self.counters[prefix]}"
            entry = {
                "value": entity.value,
                "category": entity.category,
                "label": CATEGORY_LABELS.get(entity.category, entity.category),
                "pseudonym": pseudonym,
                "enabled": True,
                "created_at": _now(),
            }
            self.entries[key] = entry
            return pseudonym
        # La catégorie peut être affinée entre deux runs (NER vs regex).
        entry["category"] = entry.get("category") or entity.category
        return entry["pseudonym"]

    def pseudo_for(self, entity: Entity, mode: str) -> str:
        """Texte de remplacement dans le document selon le mode choisi.

        L'entité est enregistrée dans les deux cas (la correspondance recense
        toutes les entités traitées, y compris en mode masquage).
        """
        self.get_or_assign(entity)
        if mode == MODE_MASK:
            return DEFAULT_MASK.get(entity.category, "[ANONYMISÉ]")
        return self.entries[entity.key]["pseudonym"]

    def set_pseudonym(self, entity: Entity, pseudonym: str) -> None:
        """Applique un pseudonyme édité par l'utilisateur."""
        key = entity.key
        self.get_or_assign(entity)
        pseudonym = pseudonym.strip()
        if pseudonym and pseudonym != self.entries[key]["pseudonym"]:
            self.entries[key]["pseudonym"] = pseudonym

    def to_json(self, file_name: str, file_hash: str) -> dict:
        return {
            "file_name": file_name,
            "file_hash": file_hash,
            "updated_at": _now(),
            "counters": dict(sorted(self.counters.items())),
            "entries": [
                {
                    "value": entry["value"],
                    "category": entry["category"],
                    "label": entry["label"],
                    "pseudonym": entry["pseudonym"],
                    "enabled": entry.get("enabled", True),
                    "created_at": entry.get("created_at"),
                }
                for entry in self.entries.values()
            ],
        }

    @classmethod
    def from_json(cls, data: dict) -> "Mapping":
        mapping = cls()
        for entry in data.get("entries", []):
            try:
                entity = Entity(category=entry["category"], value=entry["value"])
            except (KeyError, TypeError):
                continue
            key = entity.key
            mapping.entries[key] = {
                "value": entity.value,
                "category": entry["category"],
                "label": entry.get("label", CATEGORY_LABELS.get(entry["category"], "")),
                "pseudonym": entry["pseudonym"],
                "enabled": entry.get("enabled", True),
                "created_at": entry.get("created_at"),
            }
        mapping.counters = {
            str(prefix): int(n) for prefix, n in data.get("counters", {}).items()
        }
        return mapping

    def to_csv(self) -> str:
        buffer = io.StringIO()
        writer = csv.writer(buffer)
        writer.writerow(["pseudonyme", "categorie", "type", "valeur_active", "valeur"])
        for entry in self.entries.values():
            enabled = "oui" if entry.get("enabled", True) else "non (ignorée)"
            writer.writerow(
                [
                    entry["pseudonym"],
                    entry["category"],
                    entry["label"],
                    enabled,
                    entry["value"].replace("\n", " ").replace("\r", " "),
                ]
            )
        return buffer.getvalue()


def replace_text(text: str, entities: list, mapping: "Mapping", mode: str) -> tuple[str, int]:
    """Remplace les occurrences des entités dans une chaîne (cellules Excel…).

    Retourne (nouveau texte, nombre de remplacements). Les valeurs les plus
    longues sont prioritaires ; la recherche est insensible à la casse.
    """
    from .detect import find_matches  # import local : éviter un cycle

    matches = find_matches(text, entities)
    if not matches:
        return text, 0
    out: list[str] = []
    last = 0
    for m in matches:
        out.append(text[last:m.start])
        out.append(mapping.pseudo_for(m.entity, mode))
        last = m.end
    out.append(text[last:])
    return "".join(out), len(matches)


class MappingStore:
    """Persistance des correspondances : un JSON par hash de document.

    Le lock est partagé au niveau module : server.py crée une instance par
    appel, un lock par instance ne sérialiserait rien entre threads.
    """

    def __init__(self, data_dir: Path | None = None) -> None:
        self.data_dir = Path(data_dir) if data_dir else get_data_dir()
        self.mappings_dir = self.data_dir / "mappings"
        self.mappings_dir.mkdir(parents=True, exist_ok=True)

    def _path(self, file_hash: str) -> Path:
        safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in file_hash)
        return self.mappings_dir / f"{safe}.json"

    def load(self, file_hash: str) -> Mapping:
        """Charge la correspondance d'un document.

        Un fichier absent → correspondance vierge. Un fichier corrompu ou
        illisible → RuntimeError : panne de stockage visible, jamais de
        pseudonymes instables en silence.
        """
        path = self._path(file_hash)
        if not path.exists():
            return Mapping()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            mapping = Mapping.from_json(data)
            if not isinstance(mapping, Mapping):
                raise TypeError("contenu de correspondance invalide")
            for key, entry in mapping.entries.items():
                pseudonym = entry["pseudonym"] or ""
                prefix = pseudonym.rsplit(" ", 1)[0] if pseudonym else None
                if prefix in COUNTER_PREFIX.values():
                    num = pseudonym.rsplit(" ", 1)[-1]
                    if num.isdigit():
                        mapping.counters[prefix] = max(
                            mapping.counters.get(prefix, 0), int(num)
                        )
            return mapping
        except (json.JSONDecodeError, OSError, AttributeError, TypeError,
                KeyError, ValueError) as exc:
            raise RuntimeError(
                f"La table de correspondance stockée est illisible "
                f"({exc.__class__.__name__}) : une correspondance fraîche sera "
                f"utilisée pour ce document."
            ) from exc

    def save(self, file_hash: str, mapping: Mapping, file_name: str) -> None:
        path = self._path(file_hash)
        with _STORE_LOCK:
            try:
                path.write_text(
                    json.dumps(mapping.to_json(file_name, file_hash), ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            except OSError as exc:
                # Panne de stockage local : erreur visible, jamais de
                # pseudonyme instable en silence.
                raise RuntimeError(f"Impossible de sauvegarder la correspondance : {exc}") from exc
