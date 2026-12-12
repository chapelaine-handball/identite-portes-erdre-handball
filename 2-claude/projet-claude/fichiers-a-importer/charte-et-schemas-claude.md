# Charte Graphique Unifiee — La Chapelaine · Porterie (PHB) · Alliance Portes de l'Erdre

## 1. Les 6 Profils Officiels (`identity`)

| Profil | Entite | Couleur primaire | Secondaire | Fond clair (Word/PPTX) | Filigrane | Salles & Contacts |
|---|---|---|---|---|---|---|
| `chapelaine` | **La Chapelaine Handball** | `#36A611` | `#A4D233` | `#F1F9EE` | Lapin | La Coutanciere, Mazaire · `chapelaine@handball-44.fr` · `www.chapelaine-handball.fr` · `@chap_handball` |
| `porterie` | **Porterie Handball (PHB)** | `#F69200` | `#FEC306` | `#FFF8EB` | Phenix | Jean Jahan, Port Boyer · `porteriehandball44@gmail.com` · `www.phb-nantes.fr` · `06 79 63 35 36` · `@porterie_handball` |
| `alliance` | **Alliance Portes de l'Erdre** | `#36A611` + `#F69200` | `#FEC306` | `#F8FAFC` | Phenix (G) + Lapin (D) | Multi-salles / Programme WE / Resultats du mois |
| `alliance-chapelaine` | **Alliance -> La Chapelaine** | `#36A611` | `#A4D233` | `#F1F9EE` | Lapin | Match Alliance a La Coutanciere / Mazaire |
| `alliance-porterie` | **Alliance -> Porterie** | `#F69200` | `#FEC306` | `#FFF8EB` | Phenix | Match Alliance a Jean Jahan / Port Boyer |
| `alliance-gesvres` | **Alliance -> HBC Gesvres / Treillieres** | `#7C3AED` | `#E5247A` | `#F5F0FF` | Geometrique Gesvres | Salle Olympie (Treillieres) · Collectifs SM2, U19M1/M2, U17F · Tri-blasons `Chap x PHB x HBC Gesvres` |

---

## 2. Typographies

- **Word (`.docx`) et PowerPoint (`.pptx`)** : 100 % polices natives Office — **`Aptos Display`** (titres, KPI) et **`Aptos`** (corps, tableaux, pieds de page).
- **Instagram (`1080x1350` et `1080x1920`)** :
  - Titres en capitales : **`Bebas Neue`** (alt. Canva : `Antonio`)
  - Dates, jours, gymnases, mois : **`Edo`** (Canva) / **`Permanent Marker`** (rendu local & Web)
  - Corps, divisions, adversaires : **`Malik`** / **`Aileron`** (Canva) / **`Barlow`** (rendu local & Web)
  - Accroches bonus : **`Contrail One`** (alt. Canva : `More Sugar`)

---

## 3. Regles graphiques et editoriales strictes

1. **Bureautique (Word / PowerPoint)** :
   - **Mode Clair (`#FFFFFF`) prioritaire** pour l'impression (option `--dark-cover` disponible sur PowerPoint).
   - Toujours utiliser le logo Alliance fonce (`logo-alliance-light-bg.png`) sur fond blanc.
2. **Instagram (Post 4:5 `1080x1350` et Story 9:16 `1080x1920`)** :
   - Fond noir profond **`#000000`**, textes principaux blancs **`#FFFFFF`**, deux halos radiaux aux coins.
   - Safe-zones Story obligatoires : **`>= 195px`** en haut et **`>= 225px`** en bas.
   - **Grille de scores** : Victoire **`#36A611`** (Vert), Defaite **`#EF4444`** (Rouge), Match nul **`#FFFFFF`** (Blanc).
3. **Exceptions couleurs autorisees uniquement sur** :
   - Couvertures & grilles mensuelles (`monthly-cover` / `monthly-grid`) : Septembre `#818CF8` (`I`), Octobre `#F43F8E` (`II`), Novembre `#38BDF8` (`III`), Decembre `#F87171` (`IV`), Janvier `#22D3EE` (`V`), Fevrier `#FBBF24` (`VI`), Mars `#34D399` (`VII`), Avril `#C084FC` (`VIII`), Mai `#FB923C` (`IX`), Juin `#A4D233` (`X`).
   - Evenements speciaux (`event`) : Coupe `#FEC306`, Octobre Rose `#EC4899`, Noel `#DC2626` + `#FEC306`, Tour'Noir `#39FF14` + `#FF6B00`.
4. **Formulations obligatoires** :
   - `Match à l'extérieur` (avec couleur bleu `#418AB3` et sans pastille buvette)
   - `Bar et restauration sur place`
   - `Début de la phase retour`
5. Ne jamais inventer un horaire, une salle, un adversaire, un score ou un contact manquant.


# Schemas JSON de Generation (`generate_docx.py`, `generate_pptx.py`, `generate_instagram.py`)

## 1. Document Word (`.docx`)
```json
{
  "identity": "alliance-chapelaine",
  "category": "DOCUMENT OFFICIEL · SAISON 2026-2027",
  "title": "Titre principal du document",
  "subtitle": "Sous-titre explicatif",
  "blocks": [
    { "type": "heading1", "text": "1. Organisation sportive" },
    { "type": "paragraph", "text": "Texte courant redige en Aptos 10.5pt." },
    { "type": "bullets", "items": ["Element 1", "Element 2"] },
    { "type": "callout", "title": "A retenir", "text": "Encadre aux couleurs du profil." },
    { "type": "table", "headers": ["Equipe", "Salle", "Horaire"], "rows": [["SM1", "La Coutanciere", "20h30"]] }
  ]
}
```

## 2. Presentation PowerPoint (`.pptx`)
Layouts disponibles : `title`, `title_dark`, `section`, `content`, `two_columns`, `table_kpis`, `media_split`, `closing`.
```json
{
  "identity": "porterie",
  "slides": [
    { "layout": "title", "kicker": "SAISON 2026-2027", "title": "Porterie Handball", "subtitle": "Presentation Club", "date": "Nantes" },
    { "layout": "content", "kicker": "PROJET", "title": "Priorites de la saison", "bullets": ["Point 1", "Point 2"] },
    { "layout": "table_kpis", "kicker": "CHIFFRES CLES", "title": "Bilan sportif", "kpis": [{"value": "280", "label": "Licencies"}], "headers": ["Collectif", "Niveau"], "rows": [["SM1", "Honneur Region"]] },
    { "layout": "closing", "kicker": "CONTACTS", "title": "Rejoignez le PHB" }
  ]
}
```

## 3. Visuels Instagram (`post` = `1080x1350`, `story` = `1080x1920`)
Templates supportes : `game-day`, `weekend-schedule`, `monthly-cover`, `monthly-grid`, `inscriptions`, `portrait`, `event`.

### Exemple `game-day`
```json
{
  "identity": "alliance-porterie",
  "template": "game-day",
  "date": "SAMEDI 25/01",
  "venue_label": "JEAN JAHAN",
  "away": false,
  "matches": [
    { "time": "20H30", "team": "SM1 - HONNEUR REGION", "opponent": "Union Sud Mayenne 3" }
  ],
  "bonus_message": "Début de la phase retour",
  "buvette": true
}
```
*(Pour un deplacement : `"away": true`, `"venue_label": "MATCH À L'EXTÉRIEUR"`, `"buvette": false`.)*

### Exemple `weekend-schedule`
```json
{
  "identity": "alliance",
  "template": "weekend-schedule",
  "weekend": "WE DU 18-19 JANVIER",
  "groups": [
    {
      "venue_key": "coutanciere",
      "label": "LA COUTANCIERE",
      "day": "SAMEDI 18/01",
      "matches": [{ "time": "19H00", "team": "SF1", "opponent": "HBC Orvault" }]
    },
    {
      "venue_key": "olympie",
      "label": "SALLE OLYMPIE",
      "day": "SAMEDI 18/01",
      "matches": [{ "time": "20H30", "team": "SM2", "opponent": "Sautron" }]
    }
  ],
  "bonus_message": "BONS MATCHS A TOUTES NOS EQUIPES !"
}
```

### Règles de style v1.3 (strictes & obligatoires)
- **Zéro barre épaisse colorée** en haut (`border-top`, `top_band`) ou sur le côté (`border-left`, `left_stripe`, `w:left sz="24"`) : utiliser uniquement des bordures fines et uniformes sur les 4 côtés (`1px` en HTML/CSS, `sz="6"` en Word, `Pt(1)` en PowerPoint).
- **Rayons d'arrondi (`border-radius`) divisés par deux** : `7px`–`9px` max pour les cartes, `4px`–`6px` pour les badges/boutons, `12px` max pour les pilules (`adjustments[0]` entre `0.015` et `0.03` sur PowerPoint).
- **Polices strictement verrouillées (interdit d'en utiliser d'autres)** :
  - Office (Word / PowerPoint) : **`Aptos Display`** et **`Aptos`** uniquement.
  - Instagram & Web : **`Bebas Neue`**, **`Permanent Marker`** (`Edo` sur Canva), **`Barlow`** (`Malik` sur Canva) et **`Contrail One`** uniquement (aucun `Arial`, `Segoe UI`, `Roboto`, `monospace` ou police système générique).
- **Affiches (événements, tournois, forums)** : **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
