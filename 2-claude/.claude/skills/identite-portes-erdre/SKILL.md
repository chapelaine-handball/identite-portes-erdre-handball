---
name: identite-portes-erdre
description: "Genere des documents Word (.docx), presentations PowerPoint (.pptx) et visuels Instagram (1080x1350 et 1080x1920) conformes a la charte graphique de La Chapelaine Handball, Porterie Handball (PHB), l'Alliance Portes de l'Erdre et l'entente HBC Gesvres."
---

# Identite Graphique — La Chapelaine · Porterie (PHB) · Alliance Portes de l'Erdre

Ce skill permet a **Claude** (Claude.ai Skills, Claude Code, Claude Artifacts) de produire des supports officiels Word, PowerPoint et Instagram fideles a la charte du club.

## 1. Choisir UN profil officiel parmi les 6
Consulter `assets/brand-tokens.json` et `references/charte-graphique.md` :
- `chapelaine` : La Chapelaine Handball solo (Vert `#36A611` + Citron `#A4D233`, La Coutanciere / Mazaire)
- `porterie` : Porterie Handball / PHB solo (Orange `#F69200` + Or `#FEC306`, Jean Jahan / Port Boyer)
- `alliance` : Alliance Portes de l'Erdre globale (Duo Vert `#36A611` + Orange `#F69200`, La Chapelaine × PHB uniquement, sans HBC Gesvres)
- `alliance-chapelaine` : Alliance declinee La Chapelaine (`#36A611` dominant)
- `alliance-porterie` : Alliance declinee Porterie / PHB (`#F69200` / `#FEC306` dominant)
- `alliance-gesvres` : **Entente Erdre et Gesvres** (`#36A611` + `#F69200`, accents `#7C3AED`/`#E5247A`, tri-blasons `Chap × PHB × HBC Gesvres`, 5 salles dont Salle Olympie)

## 2. Methode de generation dans Claude

### Option A — Avec outil d'execution de code / terminal Python (recommande)
1. Lire `references/schemas-json.md` et construire un fichier `spec.json`.
2. Executer depuis le dossier du skill :
   - **Word (`.docx`, Mode Clair `#FFFFFF`, `Aptos Display` + `Aptos`)** :
     ```bash
     python3 scripts/generate_docx.py --input spec.json --output document.docx
     ```
   - **PowerPoint (`.pptx`, 16:9 Mode Clair `#FFFFFF`, thème natif & 9 dispositions intégrées, en-têtes/pieds de page compacts, option `--dark-cover`)** :
     ```bash
     python3 scripts/generate_pptx.py --input spec.json --output presentation.pptx
     ```
   - **Instagram PNG (`post` = `1080x1350`, `story` = `1080x1920`, fond `#000000`)** :
     ```bash
     python3 scripts/generate_instagram.py --engine pillow --format post --input spec.json --output post.png
     ```
   *(Note : `fonts_bundle.py` embarque deja les 5 polices TTF du club et les decompresse automatiquement en memoire temporaire lors du rendu `--engine pillow`.)*

### Option B — Avec connecteur MCP Canva (si actif)
Suivre `references/canva-mcp-workflow.md` (`copy-design` puis edition securisee).

### Option C — Sans execution de code (Claude Artifacts uniquement)
Suivre `references/claude-artifact-html.md` pour livrer un Artifact HTML `1080x1350` ou `1080x1920` avec export PNG integre.

## 3. Regles strictes a verifier avant livraison
- **Word / PowerPoint** : Mode Clair `#FFFFFF` prioritaire, polices `Aptos Display` + `Aptos`, logo `logo-alliance-light-bg.png` sur fond blanc.
- **Instagram** : fond `#000000`, textes blancs `#FFFFFF`, safe-zones Story `>= 195px` haut et `>= 225px` bas.
- **Scores** : Vert `#36A611` (victoire), Rouge `#EF4444` (defaite), Blanc `#FFFFFF` (nul).
- **Exceptions couleurs** uniquement sur `monthly-cover` / `monthly-grid` et `event` (Coupe, Octobre Rose, Noel, Tour'Noir).
- **Formulations officielles** : `Match à l'extérieur`, `Bar et restauration sur place`, `Début de la phase retour`.
- Ne jamais inventer d'information manquante (date, heure, salle, score, adversaire) : poser la question si besoin.
- **Style strict v2.2** : **interdiction absolue des bords `solid`** (`border: ... solid`, `<w:val="single">`, contours de cartes/tableaux PPTX/Instagram) — utiliser des aplats de surfaces sans bordure ; zéro barre épaisse colorée ; arrondis divisés par deux (`border-radius` `4px`–`9px`, max `12px`) ; polices exclusives (`Aptos Display` + `Aptos` en Office ; `Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One` en Instagram/Web).
- **Affiches (événements, tournois, forums)** : **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
