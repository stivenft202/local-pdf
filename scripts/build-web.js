// Copia las librerías libres desde node_modules a src/renderer/vendor
// para que la app funcione 100% local, sin internet.
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const vendor = path.join(root, 'src', 'renderer', 'vendor');
fs.mkdirSync(path.join(vendor, 'ocr'), { recursive: true });
const copies = [
  ['node_modules/@cantoo/pdf-lib/dist/pdf-lib.min.js', 'pdf-lib.min.js'],
  ['node_modules/pdfjs-dist/legacy/build/pdf.min.js', 'pdf.min.js'],
  ['node_modules/pdfjs-dist/legacy/build/pdf.worker.min.js', 'pdf.worker.min.js'],
  ['node_modules/jszip/dist/jszip.min.js', 'jszip.min.js'],
  ['node_modules/mammoth/mammoth.browser.min.js', 'mammoth.browser.min.js'],
  ['node_modules/xlsx/dist/xlsx.full.min.js', 'xlsx.full.min.js'],
  ['node_modules/tesseract.js/dist/tesseract.min.js', 'tesseract.min.js'],
  ['node_modules/tesseract.js/dist/worker.min.js', 'ocr/worker.min.js'],
  ['node_modules/tesseract.js-core/tesseract-core-simd-lstm.wasm.js', 'ocr/tesseract-core-simd-lstm.wasm.js'],
  ['node_modules/@tesseract.js-data/spa/4.0.0_best_int/spa.traineddata.gz', 'ocr/spa.traineddata.gz']
];
let total = 0;
for (const [src, dst] of copies) {
  const from = path.join(root, src);
  const to = path.join(vendor, dst);
  fs.copyFileSync(from, to);
  total += fs.statSync(to).size;
  console.log(dst, (fs.statSync(to).size / 1048576).toFixed(2), 'MB');
}
console.log('Vendor total:', (total / 1048576).toFixed(2), 'MB');
