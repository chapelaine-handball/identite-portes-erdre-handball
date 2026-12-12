# Workspace Antigravity — Identite Graphique Portes de l'Erdre Handball

Ce workspace contient tout le systeme de marque de **La Chapelaine Handball**, **Porterie Handball (PHB)**, **Alliance Portes de l'Erdre** et **HBC Gesvres / Treillieres**.

## Regles d'utilisation dans Antigravity
1. Le skill actif est `.agents/skills/identite-portes-erdre/SKILL.md`.
2. Pour toute demande de document Word, PowerPoint ou visuel Instagram :
   - Rattacher la demande a l'un des 6 profils (`chapelaine`, `porterie`, `alliance`, `alliance-chapelaine`, `alliance-porterie`, `alliance-gesvres`).
   - Utiliser `scripts/generate_docx.py`, `scripts/generate_pptx.py`, ou `scripts/generate_instagram.py` avec les dependances Python (ou le environnement `.venv` du projet parent si configure, sinon installer `python-docx python-pptx pillow`).
   - Pour les visuels Canva editables, suivre `.agents/skills/identite-portes-erdre/references/canva-resources.md` avec le connecteur `canva_canva`.
3. Ne jamais modifier les modeles source dans `templates/` ou `examples/` : generer toujours les sorties utilisateur dans un fichier nomme selon la demande.
- **Style strict v1.3** : zéro barre épaisse colorée en haut ou sur le côté (`border-top`/`border-left`), arrondis divisés par deux (`border-radius` `4px`–`9px`, max `12px`), et polices exclusives interdites à tout fallback (`Aptos Display` + `Aptos` en Office ; `Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One` en Instagram/Web).
