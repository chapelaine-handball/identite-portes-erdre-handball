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
