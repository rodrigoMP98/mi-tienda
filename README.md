# Mi Tienda

App instalable (PWA) para registrar ventas, gastos y marcas de una tienda de ropa.
Funciona sin internet y sincroniza con una hoja de Google Sheets.

- `index.html`, `store.js`: la app (todo se guarda primero en el celular).
- `sw.js`, `manifest.webmanifest`, `icon-*.png`: permiten instalarla y abrirla sin internet.
- `apps-script/Code.gs`: servidor que se pega en Google Apps Script, ligado a la hoja de cálculo.

Los datos viven en el celular y se copian a Google Sheets (pestañas Ventas, Gastos y Marcas).
