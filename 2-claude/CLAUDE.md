# Instructions Claude Code — Portes de l'Erdre Handball

Ce dossier `2-claude` contient :
- Le skill pret pour Claude Code dans `.claude/skills/identite-portes-erdre/`
- Les scripts `scripts/generate_docx.py`, `scripts/generate_pptx.py`, `scripts/generate_instagram.py`
- Les modeles Office dans `templates/word/` et `templates/powerpoint/`

Consulter `.claude/skills/identite-portes-erdre/SKILL.md` et `.claude/skills/identite-portes-erdre/references/schemas-json.md` pour generer tout support Word, PowerPoint ou Instagram conforme a la charte.
- **Style strict v2.2** : **interdiction absolue des bords `solid`** (`border: ... solid`, `<w:val="single">`, contours de boîtes PPTX/Instagram) — séparer les blocs par aplats de surfaces contrastés ; zéro barre épaisse colorée ; arrondis divisés par deux (`border-radius` `4px`–`9px`, max `12px`) ; polices exclusives (`Aptos Display` + `Aptos` en Office ; `Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One` en Instagram/Web).
