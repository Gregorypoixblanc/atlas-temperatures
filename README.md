# Atlas · Températures petit-déjeuner

Appli tablette pour les relevés de température du petit-déjeuner (buffet froid / chafing dish).

- Froid : vert ≤ 4 °C, orange ≤ 7 °C (limite AFSCA), rouge au-dessus.
- Chaud : vert ≥ 63 °C (règle maison), orange ≥ 60 °C (limite AFSCA), rouge en dessous.

Configuration (produits, seuils, moments) : en haut du script dans `index.html`.
Cahier Google : `google/Code.gs`, et l'adresse du déploiement dans `SHEET_URL`.
Après une modification, changer `VERSION` dans `sw.js`.
