# Fallback Artifact HTML interactif (si Python indisponible)

Si l'execution de code Python n'est pas activee dans la session, produire un **Artifact HTML** autonome (`1080x1350` pour Post ou `1080x1920` pour Story) avec :
1. Import Google Fonts (`Bebas Neue`, `Permanent Marker`, `Barlow`, `Contrail One`).
2. Fond `#000000`, halos radiaux aux coins haut-gauche et bas-droite selon le profil.
3. Safe-zones Story (`padding-top: 195px`, `padding-bottom: 225px`).
4. Bouton hors-cadre « Telecharger en PNG (1080px) » base sur `html2canvas`.
