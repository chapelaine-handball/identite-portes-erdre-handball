---
name: identite-portes-erdre
description: Génère des documents Word (.docx), présentations PowerPoint (.pptx) et visuels Instagram (1080x1350 et 1080x1920, en PNG ou via le MCP Canva) conformes à la charte graphique de La Chapelaine Handball, Porterie Handball (PHB), Portes de l'Erdre et HBC Gesvres.
---

# Identité Graphique — Antigravity Skill

Ce skill s'utilise directement en clonant le dépôt `https://github.com/chapelaine-handball/identite-portes-erdre-handball.git` et en l'ouvrant à sa racine dans **Google Antigravity**.

## 1. Identifier le profil parmi les 6 officiels
- `chapelaine` : La Chapelaine Handball solo (`#36A611` / `#A4D233`)
- `porterie` : Porterie Handball / PHB solo (`#F69200` / `#FEC306`)
- `alliance` : Portes de l'Erdre globale (`#36A611` + `#F69200`, La Chapelaine × PHB uniquement, sans HBC Gesvres)
- `alliance-chapelaine` : Déclinaison Portes de l'Erdre → La Chapelaine (`#36A611` dominant)
- `alliance-porterie` : Déclinaison Portes de l'Erdre → Porterie / PHB (`#F69200` / `#FEC306` dominant)
- `alliance-gesvres` : **Entente Erdre et Gesvres** (`#36A611` + `#F69200`, tri-blasons `Chapelaine × PHB × HBC Gesvres`, 5 salles dont Salle Olympie)

Consulter `references/charte-graphique.md` et `1-antigravity/assets/brand-tokens.json` pour les hexadécimaux, contacts et exceptions.

## 2. Production locale (Word, PowerPoint, Instagram PNG)
Consulter `references/schemas-json.md`, écrire `spec.json` puis exécuter depuis la racine du dépôt :
- **Word (`.docx`, Mode Clair `#FFFFFF`, `Aptos Display` + `Aptos`)** :
  ```powershell
  python 1-antigravity/scripts/generate_docx.py --input spec.json --output sortie.docx
  ```
- **PowerPoint (`.pptx`, 16:9 Mode Clair `#FFFFFF`, thème natif & 9 dispositions intégrées, en-têtes/pieds de page compacts, option `--dark-cover`)** :
  ```powershell
  python 1-antigravity/scripts/generate_pptx.py --input spec.json --output sortie.pptx
  ```
- **Instagram PNG (`--format post` 1080x1350 ou `--format story` 1080x1920, `--engine auto|pillow|browser`)** :
  ```powershell
  python 1-antigravity/scripts/generate_instagram.py --format post --input spec.json --output post.png
  ```

## 3. Production éditable dans Canva (si le MCP `canva_canva` est connecté)
Consulter `references/canva-resources.md` :
- Ne **jamais** éditer `DAGiAK4IEFo`, `DAGT1IzhKUs` ou `DAGxoqUh1sM` directement.
- Toujours dupliquer d'abord avec `copy-design` (`page_numbers`), ouvrir une transaction `read-design`, éditer avec `edit-design` (`finalize: "keep_open"`), montrer la miniature à l'utilisateur et n'appeler `commit` qu'après validation.

## 4. Garde-fous obligatoires
- Bureautique : Mode Clair `#FFFFFF` prioritaire, `Aptos Display` + `Aptos` uniquement, logo `logo-alliance-light-bg.png` sur fond blanc.
- Instagram : fond `#000000`, safe-zones Story `>= 195px` haut et `>= 225px` bas, scores Vert `#36A611` / Rouge `#EF4444` / Blanc `#FFFFFF`.
- Formulations obligatoires : `Match à l'extérieur`, `Bar et restauration sur place`, `Début de la phase retour`.
- Ne jamais inventer de données sportives ou administratives manquantes : demander à l'utilisateur si un horaire, une salle ou un score manque.
- **Style strict v2.2** : **interdiction absolue des bords `solid`** (`border: ... solid`, `<w:val="single">`, contours de cartes/tableaux PPTX/Instagram) — utiliser des aplats de surfaces sans bordure ; zéro barre épaisse colorée en haut ou sur le côté ; arrondis divisés par deux (`border-radius` `4px`–`9px`, max `12px`) ; polices exclusives (`Aptos Display` + `Aptos` en Office ; `Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One` en Instagram/Web).
- **Affiches (événements, tournois, forums)** : **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
