# Structure des Documents Word / Google Docs et Présentations PowerPoint / Google Slides

## 1. Document Word (`.docx`) / Google Docs — Mode Clair `#FFFFFF`
- **Polices** : **`Aptos Display`** (Titres, sous-titres, KPI) + **`Aptos`** (Corps 10.5pt, tableaux, pieds de page).
- **Logo Alliance sur fond blanc** : utiliser `assets/logos/logo-alliance-light-bg.png` (texte foncé `#14181F`).
- **Structure recommandée à livrer à l'utilisateur** :
  1. Bandeau catégorie (`DOCUMENT OFFICIEL · SAISON 2026-2027`) + Titre principal (`Aptos Display` 22pt couleur du profil) + Sous-titre.
  2. Sections `Titre 1` avec filets couleur du profil.
  3. Paragraphes aérés + listes à puces.
  4. Encadré *À retenir* sur fond teinte claire du profil (`#F1F9EE` Chapelaine, `#FFF8EB` Porterie, `#F8FAFC` Alliance, `#F5F0FF` HBC Gesvres).
  5. Tableaux avec en-tête couleur du profil (ou `#111827` pour `alliance`).

## 2. Présentation PowerPoint (`.pptx`) / Google Slides — Format 16:9 Mode Clair `#FFFFFF`
Chaque modèle `.pptx` embarque **le thème natif du profil** (`ppt/theme/theme1.xml` aux couleurs du club, polices verrouillées `Aptos Display` + `Aptos`, Masque des diapositives habillé avec logo haut-droit, filet fin et pied de page compact) ainsi que **9 dispositions en français** prêtes à l'emploi via « Nouvelle diapositive » (`Couverture`, `Titre et contenu`, `Intercalaire de section`, `Deux colonnes`, `Comparaison`, `Titre seul`, `Vide`, `Contenu et légende`, `Image et légende`). En-tête (`0,74"`) et pied de page (`0,32"`) sont volontairement compacts pour libérer `+35 %` d'espace de contenu (`y = 0,88" -> 7,08"`, largeur `12,53"`).

Layouts officiels générés par script :
1. `title` : Couverture Mode Clair (disposition native `Couverture`, grand logo haut-gauche, badges haut-droit, kicker, titre `Aptos Display` 40pt, filet primaire fin, sous-titre, lieu/date). *(Variante `title_dark` optionnelle pour écran.)*
2. `section` : Intercalaire de partie (`Intercalaire de section` : numéro géant + titre + filet fin).
3. `content` : En-tête compact + zone contenu pleine hauteur (`y = 0,88" -> 7,08"`, jusqu'à 10 points).
4. `two_columns` : Double bloc côte à côte (`6,12"` chacun) avec bordure fine `1pt`.
5. `table_kpis` : 2 à 4 chiffres clés compacts (`Aptos Display`) + tableau pleine largeur dessous.
6. `media_split` : Visuel encadré à gauche + texte structuré à droite.
7. `closing` : Slide finale avec carte contacts officiels du profil et filigrane discret.
