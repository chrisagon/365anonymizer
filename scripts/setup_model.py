# -*- coding: utf-8 -*-
"""Installe le modèle spaCy français `fr_core_news_md` dans l'environnement du projet.

Usage : uv run python scripts/setup_model.py
Idempotent : si le modèle est déjà chargable, rien n'est fait.
"""
import importlib
import subprocess
import sys

MODEL = "fr_core_news_md"
WHEEL_URL = "https://github.com/explosion/spacy-models/releases/download/fr_core_news_md-3.8.0/fr_core_news_md-3.8.0-py3-none-any.whl"


def model_installed() -> bool:
    try:
        importlib.import_module(f"{MODEL}")
        import spacy

        spacy.load(MODEL)
        return True
    except Exception:
        return False


def main() -> int:
    if model_installed():
        print(f"{MODEL} déjà installé.")
        return 0
    print(f"Installation de {MODEL} depuis {WHEEL_URL} ...")
    # Les venv créés par uv n'embarquent pas pip : passer par `uv pip install`.
    subprocess.check_call(["uv", "pip", "install", "--python", sys.executable, WHEEL_URL])
    if not model_installed():
        print("ERREUR : modèle installé mais non chargeable.", file=sys.stderr)
        return 1
    print(f"{MODEL} installé avec succès.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
