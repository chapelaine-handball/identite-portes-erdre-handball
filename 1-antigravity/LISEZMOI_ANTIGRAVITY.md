# Pack 1 — Google Antigravity (`1-antigravity`)

Pour **Google Antigravity**, il suffit de **cloner ce dépôt Git** et d'ouvrir directement sa **racine** (`identite-portes-erdre-handball/`) dans Antigravity : il n'est plus nécessaire d'isoler ce sous-dossier.

## Démarrage rapide
1. Clonez le dépôt :
   ```bash
   git clone https://github.com/chapelaine-handball/identite-portes-erdre-handball.git
   ```
2. Ouvrez le dossier racine `identite-portes-erdre-handball` dans **Antigravity** (*File → Open Folder*).
3. Antigravity détecte automatiquement `GEMINI.md` et `.agents/skills/identite-portes-erdre/SKILL.md` à la racine.
4. Installez Python 3.10+ et les paquets requis si vous générez des fichiers en local :
   ```bash
   pip install python-docx python-pptx pillow
   ```
5. Demandez par exemple :
   - *« Crée un document Word mode clair Alliance-Chapelaine pour la convocation Assemblée Générale. »*
   - *« Génère une publication Instagram 1080x1350 Game Day pour Alliance-Porterie samedi 20h30 à Jean Jahan. »*
   - *« Prépare une présentation PowerPoint 16:9 Porterie pour la présentation des partenaires. »*
6. *(Optionnel)* Si vous connectez le plugin **Canva**, Antigravity sait aussi dupliquer et pré-remplir les designs officiels du club (`DAGiAK4IEFo`, `DAGT1IzhKUs`, Brand Kit `kAFmis_DpxM`).

## Ressources utilisées depuis la racine
- `GEMINI.md` & `.agents/skills/identite-portes-erdre/` : instructions et skill Antigravity
- `1-antigravity/assets/` : logos (couleur & monochromes), filigranes, icônes, polices `.ttf`, `brand-tokens.json`
- `1-antigravity/scripts/` : `generate_docx.py`, `generate_pptx.py`, `generate_instagram.py`, `fonts_bundle.py`
- `1-antigravity/templates/word/` & `1-antigravity/templates/powerpoint/` : les 6 modèles officiels prêts à l'emploi
- `1-antigravity/examples/instagram/` : 11 visuels de démonstration PNG
