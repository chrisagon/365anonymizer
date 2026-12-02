# Anonymiseur Word & Excel

Application **100 % locale** qui anonymise les documents **Word (.docx)** et **Excel (.xlsx)** : elle détecte les noms de personnes, prénoms, sociétés, emails, téléphones, SIREN/SIRET, IBAN, puis les remplace par des pseudonymes cohérents (ou des masques) pour que vous puissiez envoyer le document à une IA ou à un tiers sans exposer de données personnelles.

**Rien ne quitte votre machine** : ni le contenu des documents, ni la table de correspondance. Aucune API externe, aucun modèle en ligne.

---

## Installation (une fois)

Prérequis : [uv](https://docs.astral.sh/uv/).

```bash
# à la racine du projet
uv sync                      # installe les dépendances Python
uv run python scripts/setup_model.py   # installe le modèle NER spaCy fr (~40 Mo)
```

> Sans le modèle spaCy, l'application fonctionne quand même : seules les PII structurées (emails, téléphones, SIREN/SIRET, IBAN) sont détectées, et un avertissement s'affiche dans l'interface.

## Lancement

### Option 1 : navigateur

```bash
uv run uvicorn src.anonymizer.server:app
```

Puis ouvrez http://localhost:8000

### Option 2 : application de bureau (Windows)

Double-clic sur **`desktop\lancer-anonymiseur.bat`** — elle démarre le serveur si besoin puis ouvre la fenêtre de l'app (emballée avec Tauri/Pake). L'exe portable `desktop\Anonymiseur.exe` existe aussi (sans installation), et un installeur `Anonymiseur.msi` est disponible.

## Utilisation

1. **Choisir un document** — glissez un `.docx` ou `.xlsx`, ou parcourez.
2. **Revoir les entités détectées** — chaque occurrence de nom/société/PII apparaît dans un tableau :
   - décochez ce qui doit **rester en clair** (l'entité est alors mémorisée, voir Lexique) ;
   - modifiez librement le pseudonyme proposé (`Personne 1`, `Société 1`, `Anonymisé 1`…) ;
   - ajoutez manuellement ce que la détection a manqué (champ « Valeur à anonymiser »).
3. **Choisir le mode** :
   - **Pseudonymes cohérents** (défaut) — `Jacques Dupont` → `Personne 1` partout ; l'IA garde la structure des relations. Réversible grâce à la correspondance.
   - **Masquage** — `Jacques Dupont` → `[PERSONNE]` ; plus radical, analyse IA moins fine.
4. **Anonymiser et télécharger** — le document anonymisé (`<nom>_anonymise.<ext>`) et la table de correspondance (JSON ou CSV) se téléchargent depuis la page.

### Lexique mémoire

Termes qui ne sont **ni** des sociétés **ni** des personnes (faux positifs de la détection) : quand vous décochez une entité, le terme est **mémorisé globalement** et automatiquement ignoré sur tous les documents suivants — plus besoin de le décocher chaque fois. La carte « Lexique mémoire » de l'interface liste ces termes (suppression ou ajout manuel possibles).

### Cohérence garantie

- La même valeur est toujours remplacée par le **même pseudonyme** : paragraphes, cellules, toutes les feuilles, en-têtes et pieds de page, zones de texte, notes de bas de page.
- Sur le **même fichier** ré-anonymisé plus tard, les mêmes pseudonymes sont réutilisés (correspondance persistée par empreinte du fichier).
- La mise en forme Word (gras, styles, tableaux) et la structure Excel (feuilles, formules) sont **préservées** ; les fichiers originaux ne sont jamais modifiés.

## Emplacement des données locales (toutes gitignorées)

| Fichier | Rôle |
|---|---|
| `data/mappings/<empreinte>.json` | correspondance vrai ↔ pseudonyme, par document |
| `data/lexicon.json` | lexique des termes à ne jamais anonymiser |
| `data/out/` | copie locale de chaque document anonymisé |

Téléchargez toujours la **correspondance** à côté du document anonymisé : c'est elle qui permet de réinjecter les vraies valeurs plus tard (par exemple pour décrypter la réponse d'une IA).

## Limitations connues (v1)

- Formats : `.docx` et `.xlsx` uniquement (pas de `.doc`, `.pdf`, `.pptx`).
- Word : le texte des diagrammes SmartArt n'est pas couvert (zones de texte et notes le sont).
- Excel : les images et graphiques d'un classeur existant sont perdus dans la copie anonymisée (limitation openpyxl) — un avertissement vous prévient à l'upload.
- La qualité de détection des noms dépend du modèle spaCy : **relisez toujours la liste des entités** avant d'anonymiser.

## Tests

```bash
uv run pytest tests/ --tb=short
```
