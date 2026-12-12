# Pack 2 — Claude (`2-claude`)

Ce dossier est **100 % dedie a Claude** (Claude.ai Skills, Projets Claude et Claude Code). Il ne contient aucun fichier `.ttf` ni `.svg` dans les archives d'import Claude afin d'eviter tout blocage de type de fichier.

## Trois facons d'utiliser ce dossier avec Claude

### Option 1 — Claude.ai Skills (le plus simple pour vos collegues)
1. Ouvrez **Claude.ai** -> *Parametres* -> *Personnaliser* (ou *Fonctionnalites*) -> *Skills* -> **Importer un skill** (*Upload skill*).
2. Selectionnez directement le fichier **`identite-portes-erdre-claude-skill.zip`** present a la racine de `2-claude`.
3. Activez l'option **Execution de code** (*Code execution*) dans les parametres de Claude.ai : les 5 polices officielles du club sont deja embarquees en Python (`fonts_bundle.py`) et generent de vrais `.docx`, `.pptx` et `.png`.

### Option 2 — Projet Claude.ai (alternatif sans import de Skill)
1. Dans Claude.ai, creez un nouveau **Projet** nomme *Identite Portes de l'Erdre*.
2. Copiez-collez le contenu de `projet-claude/INSTRUCTIONS_PROJET_CLAUDE.md` dans les instructions du Projet.
3. Importez les fichiers de `projet-claude/fichiers-a-importer/` dans la base de connaissances du Projet.

### Option 3 — Claude Code (poste developpeur)
1. Ouvrez le dossier `2-claude` dans **Claude Code** : `CLAUDE.md` et `.claude/skills/identite-portes-erdre/SKILL.md` sont charges automatiquement.

## Modeles Office et exemples inclus
- `templates/word/` (6 `.docx` Mode Clair)
- `templates/powerpoint/` (6 `.pptx` 16:9 Mode Clair)
- `examples/instagram/` (11 PNG)
