# Rasca y Gana · Comercios adheridos ACQ

Página estática (sin servidor) con el listado de comercios adheridos a la campaña de la
Asociación de Comerciantes de Quart de Poblet.

- `index.html` — la página. Los textos de la campaña (importe mínimo, fechas, premios, lugar de canje)
  están juntos al principio del `<script>`, en el objeto `CAMPANA`.
- `comercios.js` — el listado. Se genera desde el Excel con:
  `python build_data.py "C:/Users/casia/Desktop/Listado comercios adheridos ok.xlsx"`
- `img/` — logos.

## Publicar en GitHub Pages
1. Crea un repositorio público en GitHub (p. ej. `rasca-acq`) y sube estos archivos (GitHub Desktop vale).
2. En el repo: **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`**.
3. En 1–2 minutos estará en `https://TU-USUARIO.github.io/rasca-acq/`.
