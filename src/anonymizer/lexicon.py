# -*- coding: utf-8 -*-
"""Lexique mémoire global des termes à ne jamais anonymiser.

Termes qui NE sont NI une société NI une personne et que l'utilisateur a
ignorés (manuellement dans la revue, ou via un choix « masquage ignoré ») :
une fois mémorisés, ils sont automatiquement ignorés sur tous les documents
suivants, sans re-décochage manuel.

Stockage: `data/lexicon.json` (gitignored), une entrée par valeur —
clé = `value.casefold()`, valeur = `{value, category, added_at}` (ISO).
Le lexique est GLOBAL : partagé par tous les documents, pas par hash.

Conventions identiques à MappingStore : absent → vide ; illisible →
RuntimeError visible ; même `_STORE_LOCK` et `get_data_dir()`.
"""
from __future__ import annotations

import json
import threading
from pathlib import Path

from .detect import Entity, ORGANIZATION
from .mapping import get_data_dir

# Lock partagé avec MappingStore (le lexique et les correspondances ne sont
# jamais écrits simultanément, mais le même verrou évite tout entrelacement).
from .mapping import _STORE_LOCK  # noqa: F401 — réexporté pour l'usage local


def _now() -> str:
    import datetime

    return datetime.datetime.now().isoformat(timespec="seconds")


class LexiconStore:
    """Termes à ignorer automatiquement, persistés localement."""

    def __init__(self, data_dir: Path | None = None) -> None:
        self.data_dir = Path(data_dir) if data_dir else get_data_dir()
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.path = self.data_dir / "lexicon.json"

    def _load_raw(self) -> dict:
        if not self.path.exists():
            return {}
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError, UnicodeDecodeError) as exc:
            raise RuntimeError(
                f"Le lexique mémoire est illisible ({exc.__class__.__name__}) : "
                f"lexique non appliqué pour cette requête."
            ) from exc
        if not isinstance(data, dict) or not all(
            isinstance(entry, dict) for entry in data.values()
        ):
            raise RuntimeError(
                "Le lexique mémoire est illisible (contenu invalide) : "
                "lexique non appliqué pour cette requête."
            )
        return data

    def _write_raw(self, data: dict) -> None:
        try:
            self.path.write_text(
                json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError as exc:
            raise RuntimeError(f"Impossible de sauvegarder le lexique : {exc}") from exc

    @staticmethod
    def key_of(value: str) -> str:
        return value.casefold()

    def has(self, key: str) -> bool:
        return LexiconStore.key_of(key) in self._load_raw()

    def _load_raw_tolerant(self) -> dict:
        """Pour les écritures : un lexique corrompu (déjà signalé à la lecture)
        est reconstruit à vide plutôt que de bloquer toute ajout/retrait."""
        try:
            return self._load_raw()
        except RuntimeError:
            return {}

    def add(self, entity: Entity) -> bool:
        """Ajoute une entité au lexique. Retourne True si nouvellement ajouté."""
        key = entity.key
        with _STORE_LOCK:
            data = self._load_raw_tolerant()
            if key in data:
                return False
            data[key] = {
                "value": entity.value,
                "category": entity.category,
                "added_at": _now(),
            }
            self._write_raw(data)
            return True

    def add_value(self, value: str, category: str = ORGANIZATION) -> bool:
        return self.add(Entity(category=category, value=value))

    def remove(self, key: str) -> bool:
        """Retire une entrée par clé (value.casefold()). Retourne True si retirée."""
        with _STORE_LOCK:
            data = self._load_raw_tolerant()
            if key not in data:
                return False
            del data[key]
            self._write_raw(data)
            return True

    def all_entries(self) -> list[dict]:
        """Entrées triées par valeur : [{key, value, category, added_at}]."""
        data = self._load_raw()
        return [
            {"key": key, **entry}
            for key, entry in sorted(data.items(), key=lambda kv: kv[1].get("value", "").casefold())
        ]
