# Créditos y licencias — PDF Local

Todo el procesamiento es local. Librerías libres usadas (vendorizadas en
`src/renderer/vendor/` por `scripts/build-web.js` desde `node_modules`):

| Librería | Uso | Licencia |
|---|---|---|
| @cantoo/pdf-lib 2.11.1 | Crear/modificar PDF, cifrar/descifrar AES-256 | MIT |
| pdfjs-dist 3.11.174 (PDF.js, Mozilla) | Miniaturas, render, extraer texto | Apache-2.0 |
| JSZip 3.10.2 | ZIP de imágenes, leer .pptx, crear .docx | MIT / GPL-3.0 |
| Mammoth 1.13.1 | Texto de .docx | BSD-2-Clause |
| SheetJS xlsx 0.18.5 | Leer .xlsx | Apache-2.0 |
| Tesseract.js 7.0.0 + tesseract.js-core | OCR local | Apache-2.0 |
| @tesseract.js-data/spa (best_int) | Datos OCR en español | Apache-2.0 |
| Electron 35 | App Windows | MIT |
| Capacitor 7 (+ Filesystem) | App Android | MIT |

Notas honestas:
- PDF a Word y Office a PDF son **básicos**: pasan el texto, no el diseño,
  colores ni imágenes. No existe conversión fiel gratuita y local en JS.
- OCR usa el modelo español "best_int" (más liviano); en escaneos borrosos
  puede cometer errores.
- Comprimir "fuerte" convierte páginas en imagen JPEG: el texto deja de ser
  seleccionable.
