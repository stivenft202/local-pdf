# PDF Local

Herramientas PDF 100% locales, sin internet, para Windows (Electron) y
Android (Capacitor). Tus archivos nunca salen de tu equipo.

Herramientas: unir, separar, comprimir, organizar páginas (rotar/mover/
borrar), imágenes a PDF, PDF a imágenes, extraer texto, proteger/quitar
contraseña, firmar dibujando, escribir texto, OCR en español (básico),
PDF a Word (formato aproximado: tamaños, negritas, colores de letra,
imágenes en su sitio y tablas simples como tabla Word) y Office a PDF
(básico, solo texto).

## Desarrollo
- `npm install` — dependencias
- `npm run build:web` — copia librerías libres a `src/renderer/vendor/`
- `npm start` — Electron
- `npm run package:win` — portable Windows en `dist/`
- Android: `npx cap add android && npm run android:sync`

Actualizaciones: botón ACTUALIZACIONES contra las releases de
`stivenft202/local-pdf` (ZIP Windows / APK Android), con ventanita
Instalar/Cancelar.
