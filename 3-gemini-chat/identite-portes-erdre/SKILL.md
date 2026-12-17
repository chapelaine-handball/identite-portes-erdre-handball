---
name: identite-portes-erdre
description: "Genere des visuels Instagram (1080x1350 et 1080x1920 via Gemini Canvas avec logos/filigranes officiels en HTTPS) et structure des documents Word/Google Docs et presentations PowerPoint/Google Slides conformes a la charte graphique de La Chapelaine Handball, Porterie Handball (PHB), l'Alliance Portes de l'Erdre et HBC Gesvres."
---

# Identité Graphique — La Chapelaine · Porterie (PHB) · Alliance Portes de l'Erdre

Ce skill permet à **Gemini** (`gemini.google.com`, via `/identite-portes-erdre` et **Canvas**) de produire des visuels Instagram complets (avec les **vrais logos, filigranes et icônes officiels chargés automatiquement en HTTPS** depuis `https://chapelaine-handball.github.io/identite-portes-erdre-handball/`) et de préparer des supports Word / Google Docs et PowerPoint / Google Slides conformes à la charte des clubs.

## 1. Identifier UN seul profil officiel parmi les 6
Consulter `references/charte-graphique.md`, `references/brand-tokens.txt` et `references/assets-urls.md` :
1. **`chapelaine`** — La Chapelaine Handball (solo) : Vert `#36A611` + Citron `#A4D233`, fond clair `#F1F9EE`. Salles : La Coutancière, Mazaire. Contacts : `chapelaine@handball-44.fr` · `www.chapelaine-handball.fr` · `@chap_handball`.
2. **`porterie`** — Porterie Handball / PHB (solo) : Orange `#F69200` + Or `#FEC306`, fond clair `#FFF8EB`. Salles : Jean Jahan, Port Boyer. Contacts : `porteriehandball44@gmail.com` · `www.phb-nantes.fr` · `06 79 63 35 36` · `@porterie_handball`.
3. **`alliance`** — Alliance Portes de l'Erdre (globale) : Duo Vert `#36A611` + Orange `#F69200`, fond clair `#F8FAFC`, La Chapelaine × PHB uniquement (sans HBC Gesvres). Usage : programme du week-end, résultats du mois.
4. **`alliance-chapelaine`** — Sous-déclinaison Alliance → La Chapelaine : Logo Alliance + rappel Chapelaine, Vert `#36A611` dominant (`#F1F9EE`). Matchs Alliance à La Coutancière / Mazaire.
5. **`alliance-porterie`** — Sous-déclinaison Alliance → Porterie (PHB) : Logo Alliance + rappel PHB, Orange `#F69200` / Or `#FEC306` (`#FFF8EB`). Matchs Alliance à Jean Jahan / Port Boyer.
6. **`alliance-gesvres`** — **Entente Erdre et Gesvres** : Logo Alliance + tri-blasons `Chapelaine × PHB × HBC Gesvres`, Vert `#36A611` + Orange `#F69200` (accents `#7C3AED` / `#E5247A`, `#F8FAFC`). 5 salles dont Salle Olympie (Treillières), collectifs SM2, U19M1/M2, U17F.

## 2. Production dans Gemini Chat + Canvas

### A. Visuels Instagram (`1080×1350` Publication ou `1080×1920` Story)
Produire dans **Gemini Canvas** un document **HTML/CSS complet et auto-contenu**, calqué sur `references/gabarit-instagram-canvas.html`, en respectant :
- Dimensions exactes du conteneur `#poster-canvas` : **`1080px × 1350px`** (Publication 4:5) ou **`1080px × 1920px`** (Story 9:16 avec `padding: 195px 60px 225px` pour les safe-zones).
- Polices Google Fonts obligatoires : **`Bebas Neue`** (titres capitales), **`Permanent Marker`** (dates, gymnases, mois), **`Barlow`** (divisions, horaires, adversaires), **`Contrail One`** (accroches courtes bonus).
- Fond noir profond **`#000000`**, textes principaux **`#FFFFFF`**, deux halos radiaux aux coins haut-gauche et bas-droite selon le profil choisi.
- **Images officielles automatiques via HTTPS (`references/assets-urls.md`)** :
  - Toujours insérer les vrais logos, filigranes (`watermark-*-dark.png`) et icônes (`icon-buvette.png`, `venue-*.png`) via leurs URLs HTTPS de `references/assets-urls.md` **avec l'attribut obligatoire `crossorigin="anonymous"` sur chaque `<img>`** (sans quoi `html2canvas` ne peut pas exporter le PNG).
  - Conserver le bouton **`Télécharger en PNG (1080px)`** (`html2canvas(..., { useCORS: true })`) dans la barre d'outils hors-cadre (et le bouton optionnel de remplacement de logo local).

### B. Word / Google Docs et PowerPoint / Google Slides
Consulter `references/modeles-word-pptx.md` et `references/assets-urls.md` :
- Toujours concevoir pour le **Mode Clair (`#FFFFFF`)** prioritaire et les polices natives **`Aptos Display`** (titres/KPI) + **`Aptos`** (corps/tableaux).
- Fournir le texte complet structuré prêt à copier ET donner le lien HTTPS direct vers le modèle `.docx` ou `.pptx` correspondant dans `references/assets-urls.md` (avec `logo-alliance-light-bg.png` sur fond blanc).

## 3. Règles éditoriales, scores & exceptions strictes
- **Grille de résultats** : Victoire **`#36A611`** (Vert), Défaite **`#EF4444`** (Rouge), Match nul **`#FFFFFF`** (Blanc).
- **Exceptions couleurs autorisées uniquement** sur :
  - Couvertures & grilles mensuelles : Septembre `#818CF8` (`I`) à Juin `#A4D233` (`X`).
  - Événements spéciaux : Coupe `#FEC306`, Octobre Rose `#EC4899`, Noël `#DC2626` + `#FEC306`, Tour'Noir `#39FF14` + `#FF6B00`.
- **Formulations obligatoires à conserver mot pour mot** :
  - `Match à l'extérieur` (couleur bleu `#418AB3`, sans pastille buvette)
  - `Bar et restauration sur place`
  - `Début de la phase retour`
- **Ne jamais inventer** un horaire, une salle, un score, un adversaire ou un contact manquant : demander les informations absentes avant de générer.
- **Style strict v2.2** : **interdiction absolue des bords `solid`** (`border: ... solid`, `<w:val="single">`, contours de cartes/tableaux) — séparer les blocs par aplats de surfaces contrastés ; zéro barre épaisse colorée ; arrondis divisés par deux (`border-radius` `4px`–`9px`, max `12px`) ; polices exclusives (`Aptos Display` + `Aptos` en Office ; `Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One` en Instagram/Web).
- **Affiches (événements, tournois, forums)** : **Canva reste la référence officielle** (`DAGxohUOlu8`, `DAHU6FAlqcY`, Brand Kit `kAFmis_DpxM`).
