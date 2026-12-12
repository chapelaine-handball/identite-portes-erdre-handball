# Ressources Canva — La Chapelaine · Porterie (PHB) · Alliance Portes de l'Erdre

Dernière vérification : `2026-12-11` (relevé direct via le MCP `canva_canva`).

---

## 1. Brand Kit & Chartes de Référence

| Ressource | ID Canva | Type | Usage |
|---|---|---|---|
| **Brand Kit Officiel** | `kAFmis_DpxM` | Brand Kit | Passer dans `create-design` (`brand_kit_id: "kAFmis_DpxM"`) |
| **Charte graphique des publications de l'Alliance** | `DAHdbNEMcgI` | Doc | Document de référence officiel des règles de publication |
| **explications Publi Insta** | `DAGc285TLmQ` | Custom (8 pages) | Modèles vierges commentés : *Publi plutôt Porterie*, *Publi plutôt Chapelaine*, *Publi Alliance* |
| **explications Story Insta** | `DAGc242ob5E` | Custom (9 pages) | Exemples de stories historiques (Game Day & Programme du week-end) |

---

## 2. Designs Modèles Actifs (Saisons 2024–2027)

### Réseaux Sociaux Instagram
| Titre du design | `design_id` | Pages | Format | Contenu principal |
|---|---|---|---|---|
| **1 INSTA NEW PUBLI 25 26** | `DAGiAK4IEFo` | 39 | `1080×1350` (Portrait 4:5) + p.39 `1600×400` | Modèle maître actif 2025–2027 : Recrutement (p.1), Maillots 10 ans PHB (p.2-4), Programme & Résultats du mois (p.6-17, p.21-31), Coupe (p.12), Game Day (p.32-35), Mercato (p.36), Inscriptions 26/27 (p.37-38), Bannière (p.39) |
| **Publi Instagram** | `DAGxoqUh1sM` | 12 | Carré `1:1` | Gabarits de base (p.1-5), Game Day (p.6-8), Trophée Patrick (p.9, p.12), Flashback Sanes Cup (p.10) |
| **stories instagram** | `DAGT1IzhKUs` | 20 | `9:16` Story | Game Day Jean Jahan / La Coutancière / Extérieur, Programme du week-end (p.5-6) |
| **portraits** | `DAHXEuAKoW8` | 2 | `1080×1350` (4:5) | Portraits split vertical (p.1 Sacha, p.2 Christophe) avec chevrons et prénom vertical |
| **VISUELS RECRUTEMENT** | `DAHT-bg5uc0` | 8 | `1080×1350` (4:5) | Recrutement Alliance, Ouvert aux essais SM/SF, Montée en Région |
| **VISUELS INSCRIPTIONS** | `DAHT-do5Cms` | 7 | `1080×1350` (4:5) | Mercato Alliance, Inscriptions 2026/2027 Chapelaine & Porterie |
| **story insta maillots collectors porterie** | `DAHHASyJgio` | 6 | `9:16` Story | Merch & 10 ans du PHB |
| **BoutiqueDeNoel** | `DAG3G02a9YE` | 1 | `1080×1350` (4:5) | Boutique de Noël Alliance |

### Affiches, Flyers & Documents
| Titre du design | `design_id` | Pages | Usage |
|---|---|---|---|
| **AFFICHES** | `DAGxohUOlu8` | 25 | Affiches A4 clubs (Vide-grenier, Trophée Patrick, Vin Show, Tour'Noir, Finalités, Arbitrage) |
| **porterie handball 2026/2027** | `DAGxc9iLDBM` | 1 | Flyer complet PHB 2026/2027 (catégories, créneaux, tarifs, alliance Chapelaine & Treillières) |
| **Flyer A4** | `DAGc27rX7EE` | 7 | Gabarit A4 encadré noir/halos sur fond blanc (idéal documents & sponsoring) |
| **Tournoi entreprises PHB** | `DAGXsj4giPc` | 6 | Présentation 16:9 Porterie Handball (fond noir + filigrane phénix) |
| **SlideShow_Coutancière** | `DAGcfo3Qqc4` | 8 | Diaporama 16:9 Chapelaine (fond vert forêt `#0B4F3A` + déchiré blanc) |
| **Votre texte de paragraphe (Tour'Noir)** | `DAHU6FAlqcY` | 2 | Affiche Tour'Noir 19 Déc. (slash diagonal néon orange/vert + bande partenaires) |

---

## 3. Dossiers Clés & Assets Logos (`logos club`)

- **Dossier `2025-2026`** : `FAFxoimlnAw`
- **Dossier `DEROULE DE L'ANNEE 26/27`** : `FAHT-MseSVs` (sous-dossiers : `COM MENSUELLE` `FAHT-Po0E70`, `JUIL - AOUT - SEPT` `FAHT-NGd-tA`, `OCT - NOV - DEC` `FAHT-AybEWQ`, `JAN - FEV - MARS` `FAHT-NrJzRw`, `AVRIL - MAI - JUIN` `FAHT-MSq9K8`)
- **Dossier `Porterie`** : `FAHT9L9WIV4`
- **Dossier `logos club`** : `FAFT1JEoUWk`
  - **HBC Gesvres (`HBC Gesvres (2).png`)** : `asset_id = "MAG3vpoawM0"` (4167×4167)
  - **RACC Nantes** : `MAG3voeo8Tw`
  - **Pontchâteau** : `MAG3vlHzhhc` / `MAG3vcRCaLI`
  - **HBC Orvault** : `MAG3vRV4G4Y`
  - **HBAL Clisson** : `MAGiQjPPsc4`
  - **USGPH Guérande La Baule** : `MAGiQtgeoDU`
  - **Montaigu** : `MAG9SCNxK_Y`
  - **CSC Le Mans** : `MAG9SIGcvTc`
  - **ASCED Riaillé** : `MAHWePFoxow` (ou `MAG9S...`)
  - **Sautron** : `MAHAdTynnTg`

---

## 4. Protocole d'édition sécurisé dans Canva

1. Ne **jamais** éditer directement `DAGiAK4IEFo`, `DAGT1IzhKUs` ou `DAGxoqUh1sM` sans duplication préalable.
2. Toujours exécuter `copy-design` avec `page_numbers: [<page>]` pour créer une copie de travail dédiée.
3. Appeler `read-design` (`open_transaction: true`, `fields: ["design_content", "thumbnails"]`), puis `edit-design` (`finalize: "keep_open"`).
4. Soumettre la miniature à l'utilisateur avant d'appeler `edit-design` avec `finalize: "commit"`.
5. Si l'utilisateur demande la déclinaison Post ↔ Story dans Canva, utiliser `resize-design` sur la copie validée.
