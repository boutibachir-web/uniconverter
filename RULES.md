# Règles

À relire au début de chaque tâche.

## Bachir

- Une pull request seulement. Jamais de push sur `main`.
- Rien n'est développé ni fusionné sans son feu vert.
- Petites PR. Une tâche à la fois.
- À la fin : un message en français simple, avec le lien `https://raw.githack.com/boutibachir-web/uniconverter/<branche>/index.html`.

## Produit

- Un seul `index.html` pour l'outil. `feedback-pr11.html` est la feuille de retour des tests, pas une deuxième application. Aucune autre page HTML. Texte de l'écran en anglais. Design simple et sobre.
- Pas de second stockage. Correspondances de colonnes : `ld_profiles_v1`. Pays choisi : `ld_output_profile_v1`. Liste des pays : `OUTPUT_PROFILES`. Formats de sortie : `ld_output_formats_v1`. Réglages : `ld_settings_v1`.
- Un code tarif n'est jamais raccourci. Les zéros ne s'ajoutent que pour atteindre 8 chiffres.
- Tester comme un utilisateur, dans Chrome, avec la souris : clic, glisser, Maj+clic, poignée. Tous les gestes, pas seulement le cas simple.

## Carte

Le détail est dans `docs/FEATURES.md`. Suisse (LINEDROP, 21 colonnes) et Allemagne (DBH, 16 colonnes) convertissent. Les autres pays affichent Coming soon. La consolidation groupe par code tarif, origine et préférence, et additionne le montant, les poids et la quantité.

Le moteur de format de sortie décrit des colonnes (position, titre, source, type). Il n'a pas d'écran. Types : Tariff number (obligatoire), Article number, Tariff key, Preference, Country of origin, Goods description, Value, Currency, Gross weight, Net weight, Quantity, Invoice number, Number of packages, Internal reference, Invoice date, Other. Tous sont uniques sauf Other. La consolidation du moteur reprend le groupe tarif / origine / préférence. Currency, Invoice number, Number of packages, Internal reference, Invoice date et Other n'y entrent pas.

## Contrôles

Avant de coder, écrire les critères de réussite. À la fin, les cocher.

`npm run check` s'arrête au premier problème : tests unitaires, anglais de l'interface, fichiers CH et DE, navigateur, règles du dépôt, texte de la PR.

Le texte de la PR doit avoir le lien raw.githack vers `index.html`, un titre `## Tests` avec au moins deux puces, et une capture (`![texte](fichier)`, une balise image, ou un lien vers un fichier `.png`).

Lire seulement les fichiers utiles. Les contrôles passent par les scripts.

Une dépendance nouvelle se déclare dans `scripts/allowed-deps.json`. Une clé `localStorage` nouvelle se déclare dans `scripts/allowed-storage.json`.
