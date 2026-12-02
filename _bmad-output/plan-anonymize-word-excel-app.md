---
title: 'App anonymisation Word/Excel'
type: feature
ticket: ''
created: '2026-12-02'
status: built
baseline_revision: 'bb5ece8'
route: 'full'
route_source: 'auto'
risk: 'medium'
review: 'quick'
review_source: 'pinned'
lenses_ran: ['quick']
review_loop_iteration: 0
context: []
---

<frozen-after-approval reason="human-owned intent — do not modify unless human renegotiates">

## Intent

**Problem:** Des documents Word (.docx) et Excel (.xlsx) contiennent des noms, prénoms et noms de sociétés. L'utilisateur veut les envoyer à une IA pour analyse sans exposer ces données personnelles.

**Approach:** Une application web **locale** (serveur Python sur la machine, navigable via navigateur) : upload d'un fichier, détection automatique des entités identifiantes (noms de personnes, prénoms, sociétés), remplacement par pseudonymes cohérents ou masquage, téléchargement du document anonymisé. La table de correspondance (pseudonyme ↔ vraie valeur) reste localement, jamais envoyée. Les deux modes d'anonymisation sont proposés dans l'UI, pseudonymes par défaut ; ré-identification hors périmètre v1 (la correspondance téléchargeable suffit à réinjecter plus tard).

**Succès si :** Un .docx et un .xlsx contenant vrais noms/prénoms/sociétés ressortent anonymisés (pseudonymes stables pour la même entité), téléchargeables, avec correspondance conservée en local.

## Boundaries & Constraints

**Always:**
- Tout le traitement des documents (parsing, détection, remplacement, génération) reste sur la machine — aucun octet du contenu d'un document ne part vers un service externe.
- Deux modes d'anonymisation disponibles dans l'UI : pseudonymes cohérents réversibles (« Personne 1 », défaut) et masquage (« [PERSONNE] »).
- Même valeur d'entité → même pseudonyme dans tout le document (cohérence entre paragraphes, cellules, feuilles, en-têtes).
- La correspondance vrai ↔ pseudonyme est stockée localement et restituée à l'utilisateur.
- La mise en forme Word (gras, styles, tableaux) et la structure Excel (feuilles, cellules) sont préservées.

**Never:**
- Envoyer le contenu d'un document ou la table de correspondance à une API externe (LLM ou cloud NER).
- Modifier/supprimer des fichiers originaux — le rendu anonymisé est un nouveau fichier avec suffixe `_anonymise`.
- Support PDF/PowerPoint en version 1 (différable).
- Détection basée sur un modèle hébergé en ligne.

## I/O & Edge-Case Matrix

| Scenario | Input / State | Expected Output / Behavior | Error Handling |
|----------|--------------|---------------------------|----------------|
| Word anonymisé | .docx avec "Jacques Dupont (directeur de Dupont SARL)" | "Personne 1 (directeur de Société 1)" partout où les mêmes entités reviennent ; mise en forme conservée | No error expected |
| Excel multi-feuilles | .xlsx où "Boulangerie Martin" apparaît en Feuil1!B2 et Feuil2!D8 | Même pseudonyme aux deux emplacements | No error expected |
| Fichier corrompu/mauvais type | upload d'un .exe ou .docx tronqué | Page indique l'erreur, fichier rejeté | Message d'erreur clair, pas de crash serveur |
| Document sans PII détectée | .docx vide de noms | Document ressorti inchangé + avertissement "aucune entité détectée" | No error expected |
| Correspondance stockée | session avec pseudonymes générés | Correspondance téléchargeable ; restaurée entre deux runs sur le même document | Panne de stockage local → erreur visible, pas de pseudonymes instables en silence |

</frozen-after-approval>

## Code Map

Repo vierge (commit `bb5ece8`, aucun fichier suivi). Architecture (architecture hébergement à valider — Open Questions) :

- `pyproject.toml` -- projet Python géré par `uv` ; dépendances : fastapi, uvicorn, python-docx, openpyxl, spacy (modèle `fr_core_news_md` installé via script setup)
- `src/anonymizer/server.py` -- FastAPI : endpoints upload, détection, application anonymisation, téléchargements
- `src/anonymizer/docx_anon.py` -- parsing python-docx : parcours runs/paragraphes/tableaux/en-têtes-pieds, remplacement préservant la mise en forme
- `src/anonymizer/xlsx_anon.py` -- parsing openpyxl : cellules (valeurs), toutes feuilles, remplacement
- `src/anonymizer/detect.py` -- détection : spaCy NER FR (PER/ORG) + regex (emails, téléphones FR, SIREN/SIRET, IBAN)
- `src/anonymizer/mapping.py` -- génération pseudonymes (Personne 1, Société 1…) persistée localement, réutilisée entre runs
- `web/index.html` -- UI : upload, revue/édition des entités détectées avant application, anonymiser, téléchargements
- `tests/test_anonymizer.py` -- tests unitaires détection + anonymisation docx/xlsx, fixtures générées en code

## Tasks & Acceptance

**Execution:**
  - [x] `pyproject.toml` -- initialiser projet uv + dépendances + script d'installation du modèle spaCy -- socle
  - [x] `src/anonymizer/detect.py` -- détection NER FR (spaCy `fr_core_news_md` : PER, ORG) + regex (emails, téléphones, SIREN/SIRET, IBAN) -- moteur d'entités
  - [x] `src/anonymizer/mapping.py` -- pseudonymes stables par type d'entité + persistance locale JSON -- cohérence intra et inter-runs
  - [x] `src/anonymizer/docx_anon.py` -- anonymisation au niveau run python-docx (paragraphe, tableaux, en-têtes/pieds) avec préservation mise en forme -- cible Word
  - [x] `src/anonymizer/xlsx_anon.py` -- anonymisation openpyxl (toutes feuilles, valeurs de cellules, formules analysées seulement si chaînes littérales) -- cible Excel
  - [x] `src/anonymizer/server.py` -- FastAPI : upload → détection → revue/édition → application → téléchargement correspondance -- orchestration
  - [x] `web/index.html` -- UI upload + revue entités + téléchargements -- interface
  - [x] `tests/test_anonymizer.py` -- tests I/O matrix, fixtures générées en code (python-docx/openpyxl) -- preuves

**Acceptance Criteria:**
- Given un .docx avec « Jacques Dupont » 3 fois, when anonymisé, then les 3 occurrences deviennent le même pseudonyme et la mise en forme (gras, style titre, tableau) est intacte
- Given un .xlsx avec la même société sur 2 feuilles, when anonymisé, then un seul pseudonyme aux 2 emplacements
- Given un fichier ni .docx ni .xlsx, when uploadé, then erreur claire affichée, rien d'écrit
- Given une anonymisation terminée, when demandée, then la correspondance vrai↔pseudonyme est téléchargeable depuis la page
- Given serveur relancé, when le même document re-anonymisé, then les mêmes pseudonymes (correspondance persistée)

## Implementation Notes

- Implémentation parsubagent (2026-12-02). 5 bugs trouvés/corrigés en vérification : champ Form `filename`→`UploadFile` ; parité Luhn inversée ; filtre bruit rejetant PII numériques ; regex IBAN trop gourmande ; bug principal : remplacement run right-to-left avec textes run en cache réinsérait l'entité originale quand plusieurs entités partageaient un run → réécriture single-pass par run.
- Audit matrice : ajout `test_mapping_store_save_failure_visible` (ligne « Correspondance stockée », panne stockage → erreur visible). Suite : 32/32 verts.
- Boot smoke : `uvicorn --port 8767` → HTTP 200 page d'accueil.

## Plan Change Log

## Review Triage Log

- Pass quick #1 (2026-12-02) — verdicts : 4 high/medium confirmés, 1 medium confirmé (images xlsx), 2 medium, 2 low, 1 false, 1 low rejeté. 9 findings.
  - #1 AC « sans PII → téléchargé en l'état » inatteignable — **high — patch**. server.py:~243 (`if not active and not request.additions: 400`) + bannière UI promet le téléchargement alors que result-card n'est révélé qu'après un run réussi ; vérifié par lecture des deux fichiers.
  - #2 Entité ajoutée à la main perdue quand aucune table de revue — **high — patch**. index.html add-btn `if (table)` et collectPayload n'assemble que les `.ent-check` ; vérifié.
  - #3 MappingStore.load silencieux sur JSON corrompu — **medium — patch**. mapping.py:~214 `except …: return Mapping()` ; matrice exige erreur visible, pas instabilité silencieuse ; vérifié.
  - #4 br/tab perdus dans runs remplacés — **false**. Réfuté par lecture du source installé : `_RunContentAppender` (docx/oxml/text/run.py:262) recrée `<w:tab/>` pour '\t' et `<w:br/>` pour '\n'/'\r' ; le getter traduit tab/br/cr vers ces caractères. Round-trip préservé (w:cr→w:br, même rendu).
  - #5 Images/graphiques xlsx perdus au round-trip openpyxl — **medium — patch**. openpyxl ne conserve pas drawings au load+save ; perte silencieuse réelle, corrigeable par avertissement visible.
  - #6 MappingStore._lock par instance, inefficace multi-threads — **low — patch**. Vrai ; app locale mono-utilisateur, rare ; fix direct (lock module-level).
  - #7 Pas de limite de taille d'upload — **medium — patch**. Lecture entière du body avant signature check ; fix direct : limite configurée + 400 clair.
  - #8 flag mapping_restored faux quand entités identiques entre runs — **low — rejeté**. Champ invisible côté UI (grep : présent uniquement dans server.py, aucun consommateur) — aucun dégât réel.
  - #9 CSV : pseudonyme édité contenant une virgule décale les colonnes — **low — patch**. Seule la colonne valeur est citée ; fix direct (citation de tous les champs).

## Design Notes

- spaCy `fr_core_news_md` (équilibre taille/précision) ; regex en complément pour formats structurés (SIREN 9 chiffres, SIRET 14, emails, téléphones FR). Liste d'entités proposée à l'utilisateur dans l'UI pour édition/ajout manuel avant application — filet humain.
- Remplacement Word : au niveau `run` pour ne pas casser la mise en passe ; si une entité chevauche plusieurs runs, fusionner le texte des runs touchés et redistribuer.
- Pseudonymes par type : « Prénom Nom » → « Personne N », prénom seul → « Personne N » (même table), société/marque → « Société N », PII structurée (email/tél/SIREN) → « Anonymisé N » avec libellé du type. Numérotation à l'ordre de première apparition.
- Correspondance : `data/` a la racine (gitignored), un JSON par document (clé = hash du fichier), pour re-runs restaurables.

## Verification

**Commands:**
- `uv run pytest tests/ --tb=short` -- expected : tous les tests verts (I/O matrix)
- `uv run uvicorn src.anonymizer.server:app` -- serveur lance sans erreur, page http://localhost:8000 fonctionnelle

**Manual checks:**
- Upload .docx/.xlsx de test, vérifier revue entités, anonymiser, télécharger, ouvrir le fichier : pseudonymes cohérents + mise en forme/structure intactes
