# Identité Graphique — La Chapelaine · Porterie (PHB) · Alliance Portes de l'Erdre

Pour **Google Antigravity**, il suffit de cloner ce dépôt (`git clone https://github.com/padewitte/identite-portes-erdre-handball.git`) et d'ouvrir directement sa racine (`GEMINI.md` et `.agents/skills/` y sont détectés automatiquement).

Pour **Claude** et **Gemini Chat**, des packs et archives `.zip` autonomes prêts à importer sont fournis dans `2-claude/` et `3-gemini-chat/`.

---

## Quel dossier donner à chaque personne ?

| Dossier | Pour quelle IA ? | Fichier principal à ouvrir / importer |
|---|---|---|
| **Racine du dépôt (`/` + `1-antigravity/`)** | **Google Antigravity** (Workspace + Canva MCP) | Cloner le repo Git et ouvrir la racine dans Antigravity (`GEMINI.md` + `.agents/skills/identite-portes-erdre/SKILL.md`) — voir [`1-antigravity/LISEZMOI_ANTIGRAVITY.md`](1-antigravity/LISEZMOI_ANTIGRAVITY.md) |
| **`2-claude/`** | **Claude** (Claude.ai Skills, Projets Claude, Claude Code) | Importer **`identite-portes-erdre-claude-skill.zip`** dans *Paramètres → Skills* (ou `projet-claude/`) — voir [`2-claude/LISEZMOI_CLAUDE.md`](2-claude/LISEZMOI_CLAUDE.md) |
| **`3-gemini-chat/`** | **Gemini Chat** (Google Gemini Web : **Skills** `/identite-portes-erdre` + **Canvas**) | Importer **`identite-portes-erdre-gemini-skill.zip`** (ou `identite-portes-erdre/SKILL.md`) sur `gemini.google.com` → *Skills* — voir [`3-gemini-chat/LISEZMOI_GEMINI_CHAT.md`](3-gemini-chat/LISEZMOI_GEMINI_CHAT.md) |

---

## Les 6 profils officiels inclus dans chaque pack

1. **`chapelaine`** : La Chapelaine Handball solo — Vert `#36A611` + Citron `#A4D233` (La Coutancière, Mazaire)
2. **`porterie`** : Porterie Handball / PHB solo — Orange `#F69200` + Or `#FEC306` (Jean Jahan, Port Boyer)
3. **`alliance`** : Alliance Portes de l'Erdre globale — Duo Vert `#36A611` + Orange `#F69200` (programme multi-salles, résultats du mois)
4. **`alliance-chapelaine`** : Alliance déclinée La Chapelaine — Logo Alliance + Vert `#36A611` dominant
5. **`alliance-porterie`** : Alliance déclinée Porterie — Logo Alliance + Orange `#F69200` / Or `#FEC306` dominant
6. **`alliance-gesvres`** : Alliance en entente HBC Gesvres / Treillières — Logo Alliance + tri-blasons + Violet `#7C3AED` + Magenta `#E5247A` (Salle Olympie)

---

## Contenu dupliqué à l'identique dans chacun des 3 dossiers
- `templates/word/` : 6 modèles `.docx` en Mode Clair `#FFFFFF` (`Aptos Display` + `Aptos`)
- `templates/powerpoint/` : 6 présentations `.pptx` 16:9 en Mode Clair (`Aptos Display` + `Aptos`)
- `examples/instagram/` : 11 visuels PNG (`1080×1350` et `1080×1920`)
- `assets/` : logos détourés, filigranes, icônes de salles, `brand-tokens.json`, polices statiques `.ttf`
- `scripts/` : `generate_docx.py`, `generate_pptx.py`, `generate_instagram.py`, `fonts_bundle.py`

---

## Déploiement Git & GitHub Pages (`padewitte.github.io`)

Le dépôt est pré-configuré (`.gitignore`, `.gitattributes`, `.github/workflows/deploy-pages.yml` et dossier `docs/`) pour publier automatiquement le portail public, les logos PNG, les filigranes, les icônes, `brand-tokens.json`, les modèles Office et les archives Skills via **GitHub Pages**.

### 1. Pousser le dépôt sur GitHub (`main`)
Depuis votre terminal Git (ou GitHub Desktop) dans le dossier `identite-portes-erdre-handball` :
```bash
git init -b main
git add .
git commit -m "Initial commit: charte graphique, packs Antigravity/Claude/Gemini et GitHub Pages"
git remote add origin https://github.com/padewitte/identite-portes-erdre-handball.git
git push -u origin main
```
*(Si vous poussez dans un dépôt projet `identite-portes-erdre-handball`, le site sera servi sur `https://padewitte.github.io/identite-portes-erdre-handball/`. Si vous poussez dans votre dépôt racine `padewitte.github.io`, il sera servi directement sur `https://padewitte.github.io/`.)*

### 2. Activer GitHub Pages sur GitHub
1. Allez dans **Settings → Pages** de votre dépôt GitHub.
2. Dans **Build and deployment → Source**, sélectionnez **GitHub Actions** *(le workflow `.github/workflows/deploy-pages.yml` déploie automatiquement le dossier `docs/` à chaque push sur `main`)*.
   *(Méthode alternative sans Actions : sélectionner **Deploy from a branch** → branche **`main`** → dossier **`/docs`**.)*
3. Une fois le site en ligne, vérifiez que `docs/index.html` s'affiche et communiquez-nous l'URL exacte pour remplacer les références locales des skills par des liens HTTPS publics.

---

## Prompt générique à copier dans n'importe quelle IA

> Respecte strictement la charte graphique officielle disponible sur https://padewitte.github.io/identite-portes-erdre-handball/ (jetons et codes couleurs : https://padewitte.github.io/identite-portes-erdre-handball/assets/brand-tokens.json). Utilise exclusivement les logos officiels (couleur ou monochrome blanc/noir selon le fond) et les polices de la charte (Aptos Display et Aptos pour Word/PowerPoint ; Bebas Neue, Permanent Marker, Barlow et Contrail One pour le Web et Instagram). Ne mets jamais de barre épaisse colorée en haut ou sur le côté et garde des arrondis discrets (<= 9px). Pour les affiches (A4/A3/événements), Canva reste la référence officielle.

> **Note Affiches** : Pour les affiches (événements, tournois, forums), **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
