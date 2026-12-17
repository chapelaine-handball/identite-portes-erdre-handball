# `agent.md` — Mémoire de projet & Règles de gouvernance du dépôt

Ce fichier résume les décisions prises tout au long de la conception du système d'identité graphique **Portes de l'Erdre Handball** et impose les règles strictes à respecter pour toute évolution future du dépôt.

---

## 1. Contexte & Sources de vérité du projet

Ce dépôt est issu d'un audit complet des ressources graphiques des deux dernières années (2024–2027) :
- **Canva** : Brand Kit officiel `kAFmis_DpxM`, charte `DAHdbNEMcgI`, modèle maître Instagram 25–27 `DAGiAK4IEFo` (39 pages, `1080×1350`), stories `DAGT1IzhKUs` (20 pages, `9:16`), carrés `DAGxoqUh1sM`, modèles commentés `DAGc285TLmQ` / `DAGc242ob5E`, portraits `DAHXEuAKoW8`, recrutement `DAHT-bg5uc0`, inscriptions `DAHT-do5Cms`, affiches `DAGxohUOlu8`, flyer PHB `DAGxc9iLDBM`, Tour'Noir `DAHU6FAlqcY`, dossier `logos club` `FAFT1JEoUWk` (`HBC Gesvres` = `MAG3vpoawM0`).
- **Instagram** : `@chap_handball` (La Chapelaine Handball) et `@porterie_handball` (Porterie Handball / PHB).
- **Master PowerPoint de référence** : base bureautique 16:9 harmonisée en **Mode Clair `#FFFFFF` prioritaire** pour l'impression (option `--dark-cover` disponible sur PowerPoint), avec **thème natif intégré par profil** (`theme1.xml`, Masque des diapositives, 9 dispositions en français prêtes pour « Nouvelle diapositive ») et **en-têtes/pieds de page compacts** (`+35 %` de surface de contenu).
- **Hébergement GitHub Pages public** : `https://chapelaine-handball.github.io/identite-portes-erdre-handball/` (déployé depuis `docs/` via `.github/workflows/deploy-pages.yml`).

---

## 2. Les 6 profils d'identité officiels (`identity`)

| Profil | Entité | Couleurs principales | Teinte claire (Office) | Salles & usages |
|---|---|---|---|---|
| `chapelaine` | **La Chapelaine Handball** (solo) | `#36A611` (Vert) + `#A4D233` (Citron) + `#0B4F3A` | `#F1F9EE` | La Coutancière, Mazaire · `chapelaine@handball-44.fr` · `www.chapelaine-handball.fr` · `@chap_handball` |
| `porterie` | **Porterie Handball / PHB** (solo) | `#F69200` (Orange) + `#FEC306` (Or) + `#DF5327` | `#FFF8EB` | Jean Jahan, Port Boyer · `porteriehandball44@gmail.com` · `www.phb-nantes.fr` · `06 79 63 35 36` · `@porterie_handball` |
| `alliance` | **Alliance Portes de l'Erdre** (globale) | Duo `#36A611` + `#F69200` (extérieur `#418AB3`) | `#F8FAFC` | La Chapelaine × PHB · Programme du week-end (Coutancière, Mazaire, Jean Jahan, Port Boyer), résultats du mois |
| `alliance-chapelaine` | **Alliance → La Chapelaine** | `#36A611` dominant | `#F1F9EE` | Logo Alliance + rappel Chapelaine · Matchs Alliance à La Coutancière / Mazaire |
| `alliance-porterie` | **Alliance → Porterie (PHB)** | `#F69200` / `#FEC306` dominant | `#FFF8EB` | Logo Alliance + rappel PHB · Matchs Alliance à Jean Jahan / Port Boyer |
| `alliance-gesvres` | **Entente Erdre et Gesvres** | `#36A611` + `#F69200` (accents `#7C3AED` / `#E5247A`) | `#F8FAFC` | Logo Alliance + tri-blasons `Chap × PHB × HBC Gesvres` · 5 salles dont Salle Olympie (Treillières) |

---

## 3. Règles graphiques impératives (NON NÉGOCIABLES)

1. **Interdiction absolue des barres épaisses colorées ET des bords `solid`** :
   - **Jamais** de `border-top` épais coloré, `border-left` épais coloré, `top_band`, `left_stripe`, `w:left w:sz="24"` ou préfixe `▌` sur les cartes, callouts, bannières ou sections.
   - **Jamais de bordures `solid` (`border: ... solid`, `<w:* w:val="single"/>`, contours/strokes de cartes/tableaux)** sur Web, Instagram, Word et PowerPoint (`v2.2+`). Utiliser uniquement des aplats de surfaces contrastés et des espacements nets sans bordure.
2. **Rayons d'arrondi (`border-radius`) divisés par deux** :
   - Garder des arrondis sobres et tendus partout :
     - Web & Instagram : `7px`–`9px` max pour les cartes/encadrés, `4px`–`6px` pour les badges/boutons, `12px` max pour les pilules (`buvette`, `tag`). Jamais de `border-radius: 999px` ou `>= 14px` sur des cartes.
     - PowerPoint (`ROUNDED_RECTANGLE`) : `adjustments[0]` entre `0.015` et `0.03` (jamais `>= 0.04`).
3. **Polices strictement verrouillées (INTERDIT d'en utiliser d'autres)** :
   - **Word (`.docx`) et PowerPoint (`.pptx`)** : **`Aptos Display`** (titres, sous-titres, KPI) et **`Aptos`** (corps, tableaux, pieds de page) **uniquement**.
   - **Instagram (`1080×1350`, `1080×1920`) et Web (`docs/index.html`, gabarits Canvas)** :
     - **`Bebas Neue`** (titres en capitales — Canva : `Bebas Neue` / `Antonio`)
     - **`Permanent Marker`** (dates, jours, gymnases, mois — Canva : `Edo` / `Telegraf`)
     - **`Barlow`** (corps, catégories, horaires, adversaires, codes, liens — Canva : `Malik` / `Aileron`)
     - **`Contrail One`** (accroches bonus — Canva : `More Sugar`)
   - **Interdiction formelle** d'introduire `-apple-system`, `Segoe UI`, `Roboto`, `Arial`, `Helvetica`, `DejaVuSans`, `LiberationSans`, `Inter`, `Plus Jakarta Sans` ou `monospace` générique dans le code CSS ou Python.
4. **Règles de couleurs & contenus** :
   - **Bureautique** : Mode Clair `#FFFFFF` prioritaire pour l'impression ; sur fond blanc, toujours utiliser `logo-alliance-light-bg.png` (texte foncé `#14181F`).
   - **Instagram** : fond noir `#000000`, textes `#FFFFFF`, double halo radial aux coins, safe-zones Story `>= 195px` haut et `>= 225px` bas.
   - **Scores** : Victoire `#36A611` (Vert), Défaite `#EF4444` (Rouge), Nul `#FFFFFF` (Blanc).
   - **Exceptions couleurs autorisées uniquement** sur les couvertures/grilles mensuelles (`monthly-cover`/`monthly-grid`, chiffres romains `I` à `X`) et événements spéciaux (`Coupe`, `Octobre Rose`, `Noël`, `Tour'Noir`).
   - **Formulations obligatoires** : `Match à l'extérieur` (`#418AB3`, sans buvette), `Bar et restauration sur place`, `Début de la phase retour`.

---

## 4. Architecture du dépôt (3 packs autonomes + portail public)

Chaque pack est **100 % indépendant** (duplication intégrale sans liens relatifs `../` inter-dossiers) :
- Racine (`GEMINI.md`, `.agents/skills/identite-portes-erdre/SKILL.md`) + `1-antigravity/` (`assets/`, `scripts/`, `templates/`, `examples/`) : Google Antigravity (cloner et ouvrir directement la racine du repo).
- `2-claude/` : Claude (`identite-portes-erdre-claude-skill.zip` sans `.ttf` ni `.svg` grâce à `fonts_bundle.py`, `.claude/skills/`, `CLAUDE.md`, `projet-claude/`, copies locales complètes).
- `3-gemini-chat/` : Gemini Chat Web (`identite-portes-erdre-gemini-skill.zip` contenant uniquement `.md`/`.txt`/`.html` + URLs HTTPS `https://chapelaine-handball.github.io/identite-portes-erdre-handball/...` avec `crossorigin="anonymous"` sur `<img>`, copies locales complètes).
- `docs/` : site GitHub Pages (`index.html` style Alliance + section Mises à jour, `.nojekyll`, `assets/` PNG + `brand-tokens.json`, `templates/`, `downloads/`).

---


- **Logos monochromes & sources supplémentaires (`v1.4`)** : `logo-{chapelaine,porterie-phb,hbc-gesvres}-monochrome-{blanc,noir}.png` dans `assets/logos/` (y compris dans `2-claude/.claude/skills/`), `assets/banners/banniere-chapelaine-helloasso.png`, et sources vectorielles `.ai` dans `assets/sources/` (hors ZIP Claude/Gemini).

## 5. Protocole OBLIGATOIRE à chaque évolution du dépôt

Toute modification apportée aux règles graphiques, aux scripts, aux assets ou aux modèles **DOIT** respecter intégralement la checklist ci-dessous avant tout commit :

1. **Mettre à jour les scripts canoniques** (`generate_docx.py`, `generate_pptx.py`, `generate_instagram.py`) et les propager à l'identique dans :
   - `1-antigravity/scripts/`
   - `2-claude/scripts/`, `2-claude/.claude/skills/identite-portes-erdre/scripts/`, `2-claude/projet-claude/fichiers-a-importer/`
   - `3-gemini-chat/scripts/`
2. **Mettre à jour toute la documentation & les skills liés** :
   - `.agents/skills/identite-portes-erdre/` (`SKILL.md`, `references/charte-graphique.md`) et `GEMINI.md` à la racine
   - `2-claude/.claude/skills/identite-portes-erdre/` (`SKILL.md`, `references/*`), `CLAUDE.md`, `projet-claude/`
   - `3-gemini-chat/identite-portes-erdre/` (`SKILL.md`, `references/charte-graphique.md`, `references/gabarit-instagram-canvas.html`, `references/assets-urls.md`, `references/brand-tokens.txt`)
3. **Régénérer tous les modèles et exemples dérivés** :
   - Les 6 `.docx` (`templates/word/`), les 6 `.pptx` (`templates/powerpoint/`) et les 11 `.png` (`examples/instagram/`) dans chacun des 3 packs ET dans `docs/templates/`.
4. **Reconstruire et synchroniser les archives ZIP** :
   - `2-claude/identite-portes-erdre-claude-skill.zip` (racine `identite-portes-erdre/`, chemins `/`, UTF-8 sans BOM / LF, **0 `.ttf`**, **0 `.svg`**) → copier vers `docs/downloads/`
   - `3-gemini-chat/identite-portes-erdre-gemini-skill.zip` (racine `identite-portes-erdre/`, chemins `/`, UTF-8 sans BOM / LF, **uniquement `.md`/`.txt`/`.html`**) → copier vers `docs/downloads/`
5. **Mettre à jour la landing page `docs/index.html`** :
   - Appliquer les mêmes règles visuelles strictes (style Alliance, zéro barre épaisse colorée, arrondis contenus, polices officielles exclusives).
   - **Ajouter une nouvelle entrée succincte en tête de la section « Mises à jour (Changelog) »**.
6. **Valider avant de pousser** :
   - Tester la génération `.docx`, `.pptx`, Instagram `1080×1350` & `1080×1920` en isolation (y compris depuis le ZIP Claude décompressé et le pack Gemini).
   - Contrôler visuellement `docs/index.html` et au moins un PNG généré.
   - Vérifier que `.venv/` reste exclu par `.gitignore`, puis commiter et exécuter `git push origin main` (et vérifier le succès du workflow `.github/workflows/deploy-pages.yml`).
- **Affiches (événements, tournois, forums)** : **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
