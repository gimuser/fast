# FAST — Méthode FAST

Repository for the French presentation on the FAST functional-analysis method.

## Files
- `Presentation_Methode_FAST.pptx`: original source presentation.
- `fast_generate.py`: reproducible redesign script.
- `v2.pptx`: redesigned Swiss-minimalist academic presentation.
- `logo.png`: existing asset reserved for a later update; the real logo is not inserted.

## Presentation context
- University: Université Sultan Moulay Slimane (USMS)
- Faculty: Faculté des Sciences Appliquées, Béni Mellal (FSA/FSABM)
- Field: Master Data Science et Sécurité des Systèmes d’Information
- Language and format: French, widescreen 16:9
- Oral duration: approximately 15–20 minutes, two presenters

## Design system in v2
- White background; navy titles (#17365D), blue accents (#2784C7), dark-grey body text (#252B33).
- Aptos typography with consistent title treatment.
- Restrained spacing and a subtle slide-number footer.
- Existing scientific content, slide order, diagrams and 16:9 format are preserved.
- Neutral `LOGO — À INSÉRER` placeholder remains on the cover; no institutional logo is fabricated.

## Generate locally
```bash
python3 -m pip install python-pptx
python3 fast_generate.py Presentation_Methode_FAST.pptx
```
Output: `v2.pptx`. GitHub Actions also builds, validates and commits this file to `main`.


## Improved presentation v3
- `v3.pptx`: revised 14-slide academic presentation with a clearer FAST explanation, corrected HOW/WHY/WHEN logic, a more developed student-record case study, and methodological references.
- `build_v3.py`: reproducible PowerPoint generator.
- `.github/workflows/build-fast-v3.yml`: automatic generation, validation, commit, and artifact publication.

Generate locally with `python -m pip install python-pptx` followed by `python build_v3.py`.
