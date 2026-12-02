# -*- coding: utf-8 -*-
"""Détection d'entités identifiantes dans des textes français — 100 % locale.

Deux compléments :
- regex pour les PII structurées : emails, téléphones FR, SIREN/SIRET, IBAN ;
- spaCy NER (`fr_core_news_md`) pour les noms de personnes (PER) et de
  sociétés (ORG).

Si le modèle spaCy n'est pas installé, la détection NER est indisponible et un
statut est exposé (`NER_STATUS`) pour que l'application affiche un
avertissement visible — la détection regex fonctionne toujours.
"""
from __future__ import annotations

import re
import threading
from dataclasses import dataclass

# --------------------------------------------------------------------------- #
# Catégories
# --------------------------------------------------------------------------- #

PERSON = "person"
ORGANIZATION = "organization"
EMAIL = "email"
PHONE = "phone"
SIREN = "siren"
SIRET = "siret"
IBAN = "iban"

CATEGORIES = (PERSON, ORGANIZATION, EMAIL, PHONE, SIREN, SIRET, IBAN)

CATEGORY_LABELS = {
    PERSON: "Personne",
    ORGANIZATION: "Société",
    EMAIL: "Email",
    PHONE: "Téléphone",
    SIREN: "SIREN",
    SIRET: "SIRET",
    IBAN: "IBAN",
}


@dataclass(frozen=True)
class Entity:
    """Une entité identifiante : catégorie + valeur exacte telle qu'écrite."""

    category: str
    value: str

    @property
    def key(self) -> str:
        """Clé de correspondance : insensible à la casse."""
        return self.value.casefold()


# --------------------------------------------------------------------------- #
# Regex : PII structurées
# --------------------------------------------------------------------------- #

EMAIL_RE = re.compile(
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}"
)

# Téléphone français fixe/mobile/+33, avec séparateurs ' ', '.', '-', '/'
# ou aucun. Exactement 10 chiffres locaux (ou 9 après indicatif).
PHONE_RE = re.compile(
    r"(?<![\d+])(?:(?:\+|00)\s*33|0)\s*[1-9](?:[\s./-]*\d{2}){4}(?!\d)"
)

# SIRET : 14 chiffres, formatés 3-3-3-5 ou d'un bloc. Validé par Luhn.
SIRET_RE = re.compile(r"(?<!\d)\d{3} ?\d{3} ?\d{3} ?\d{5}(?!\d)")

# SIREN : 9 chiffres, formatés 3-3-3 ou d'un bloc. Validé par Luhn.
SIREN_RE = re.compile(r"(?<!\d)\d{3}(?: ?\d{3}){2}(?!\d)")

# IBAN : 2 lettres (pays) + 2 chiffres de contrôle, puis blocs alphanumériques
# de 4 (dernier bloc 1 à 4). FR = 27 caractères.
IBAN_RE = re.compile(
    r"(?<![A-Za-z0-9])[A-Za-z]{2}\d{2}(?: ?[A-Za-z0-9]{4}){3,7} ?[A-Za-z0-9]{1,4}(?![A-Za-z0-9])",
    re.IGNORECASE,
)


def _luhn_ok(digits: str) -> bool:
    """Valide une chaîne de chiffres selon la formule de Luhn (SIREN/SIRET).

    Convention : en partant du chiffre le plus à droite (le contrôle), on
    double chaque deuxième chiffre.
    """
    total = 0
    length = len(digits)
    for i, ch in enumerate(digits):
        if not ch.isdigit():
            return False
        d = ord(ch) - 48
        if (length - i) % 2 == 0:  # position paire depuis la droite (1-based)
            d *= 2
            if d > 9:
                d -= 9
        total += d
    return total % 10 == 0


# Ordre de priorité : les motifs les plus spécifiques revendiquent leurs
# plages en premier, les suivants ne détectent que ce qui reste.
_REGEX_RULES = (
    (EMAIL, EMAIL_RE, None),
    (IBAN, IBAN_RE, None),
    (PHONE, PHONE_RE, None),
    (SIRET, SIRET_RE, _luhn_ok),
    (SIREN, SIREN_RE, _luhn_ok),
)


# --------------------------------------------------------------------------- #
# spaCy NER (chargement paresseux, thread-safe)
# --------------------------------------------------------------------------- #

_MODEL_NAME = "fr_core_news_md"
_nlp = None
_nlp_loaded = False
_nlp_lock = threading.Lock()
ner_status = "en attente"
NER_ERROR_KEY = "ner-error"


def _set_status(status: str) -> None:
    global ner_status
    ner_status = status


def get_nlp():
    """Charge (une seule fois) le modèle spaCy ; retourne None s'il manque."""
    global _nlp, _nlp_loaded
    if _nlp_loaded:
        return _nlp
    with _nlp_lock:
        if _nlp_loaded:
            return _nlp
        try:
            import spacy  # import local : l'app doit démarrer même sans spaCy

            nlp = spacy.load(_MODEL_NAME, disable=["tagger", "lemmatizer"])
            nlp.max_length = 2_000_000
            _nlp = nlp
            _set_status("modèle NER chargé")
        except Exception as exc:  # modèle absent ou corrompu
            _nlp = None
            _set_status(f"modèle NER indisponible ({exc.__class__.__name__}) : détection limitée aux motifs structurés")
        finally:
            _nlp_loaded = True
    return _nlp


# --------------------------------------------------------------------------- #
# Détection
# --------------------------------------------------------------------------- #

def _regex_spans(text: str) -> list[tuple[int, int, str]]:
    """Plages (start, end, catégorie) des PII structurées d'un texte."""
    claimed: list[tuple[int, int, str]] = []

    def overlaps(a: int, b: int) -> bool:
        return any(s < b and e > a for s, e, _ in claimed)

    for category, regex, validator in _REGEX_RULES:
        for m in regex.finditer(text):
            start, end = m.span()
            if overlaps(start, end):
                continue
            if validator is not None and not validator(m.group().replace(" ", "")):
                continue
            claimed.append((start, end, category))
    return claimed


def _is_noise(value: str) -> bool:
    """Bruit pour entités NER : trop court, ou sans lettre (chiffres purs)."""
    stripped = value.strip().strip(".,;:!?\"'()«»")
    if len(stripped) < 2:
        return True
    if not any(ch.isalpha() for ch in stripped):
        return True
    return False


def _is_empty(value: str) -> bool:
    """Bruit pour entités structurées regex : elles peuvent être numériques."""
    stripped = value.strip().strip(".,;:!?\"'()«»")
    return len(stripped) < 4


def detect_entities(texts, use_ner: bool = True) -> list[Entity]:
    """Détecte les entités identifiantes dans une liste d'unités de texte.

    Retourne la liste dédupliquée (catégorie, valeur), dans l'ordre de
    première apparition.
    """
    found: dict[tuple[str, str], Entity] = {}
    order: list[tuple[str, str]] = []

    nlp = get_nlp() if use_ner else None
    if use_ner and nlp is None:
        # Le statut (ner_status) sera remonté à l'utilisateur.
        pass

    for text in texts:
        if not text or not text.strip():
            continue
        claimed = _regex_spans(text)

        for start, end, category in claimed:
            value = text[start:end].strip()
            if _is_empty(value):
                continue
            ent = Entity(category=category, value=value)
            k = (ent.category, ent.key)
            if k not in found:
                found[k] = ent
                order.append(k)

        if nlp is not None:
            doc = nlp(text[:100000])
            for ent_ner in doc.ents:
                if ent_ner.label_ not in ("PER", "ORG"):
                    continue
                value = ent_ner.text.strip()
                s, e = ent_ner.start_char, ent_ner.end_char
                if any(cs < e and ce > s for cs, ce, _ in claimed):
                    continue
                if _is_noise(value):
                    continue
                category = PERSON if ent_ner.label_ == "PER" else ORGANIZATION
                entity = Entity(category=category, value=value)
                k = (entity.category, entity.key)
                if k not in found:
                    found[k] = entity
                    order.append(k)

    return [found[k] for k in order]


# --------------------------------------------------------------------------- #
# Localisation des entités dans un texte (pour le remplacement)
# --------------------------------------------------------------------------- #

@dataclass(frozen=True)
class SpanMatch:
    start: int
    end: int
    entity: Entity


def _build_value_pattern(value: str) -> re.Pattern:
    """Motif de recherche d'une valeur : insensible à la casse, délimité."""
    escaped = re.escape(value)
    # Délimitage : évite de remplacer "Dupont" dans "Duponte" ; ne gêne pas
    # "Boulangerie Martin" (l'entité complète est prioritaire, plus longue).
    return re.compile(rf"(?<!\w){escaped}(?!\w)", re.IGNORECASE | re.UNICODE)


def find_matches(text: str, entities: list[Entity]) -> list[SpanMatch]:
    """Trouve les occurrences non chevauchantes des entités dans un texte.

    Les valeurs les plus longues sont prioritaires en cas de chevauchement
    (ex. « Boulangerie Martin » prime sur « Martin »). Une même valeur écrite
    avec une casse différente est bien retrouvée.
    """
    if not text:
        return []
    accepted: list[tuple[int, int, Entity]] = []

    def overlaps(a: int, b: int) -> bool:
        return any(s < b and e > a for s, e, _ in accepted)

    # Longues d'abord ; à longueur égale, catégorie structurée avant nom.
    cat_rank = {PERSON: 3, ORGANIZATION: 3, EMAIL: 0, PHONE: 1, SIREN: 1, SIRET: 1, IBAN: 1}
    ordered = sorted(entities, key=lambda en: (-len(en.value), cat_rank.get(en.category, 2)))
    seen_keys: set[tuple[str, str]] = set()

    for entity in ordered:
        k = (entity.category, entity.key)
        if k in seen_keys:
            continue
        seen_keys.add(k)
        pattern = _build_value_pattern(entity.value)
        for m in pattern.finditer(text):
            start, end = m.span()
            if start == end:
                continue
            if overlaps(start, end):
                continue
            accepted.append((start, end, entity))

    return [
        SpanMatch(start=s, end=e, entity=en)
        for s, e, en in sorted(accepted, key=lambda t: t[0])
    ]


def overlap_key(entity: Entity) -> tuple[str, str]:
    return (entity.category, entity.key)
