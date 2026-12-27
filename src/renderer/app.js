'use strict';
/* PDF Local v0.1.3 — herramientas PDF 100% locales.
   Librerías libres vendorizadas en vendor/ (ver CREDITOS.md). */
const APP_VERSION = '0.1.3';
const REPO = 'stivenft202/local-pdf';
const { PDFDocument, StandardFonts, rgb, degrees } = PDFLib;
if (window.pdfjsLib) pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';

const $ = (s) => document.querySelector(s);
const isElectron = !!window.pdfApp;
const isCapacitor = !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());

// ---------- utilidades ----------
function fmtSize(n) {
  if (n < 1024) return n + ' B';
  if (n < 1048576) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1048576).toFixed(2) + ' MB';
}
function baseName(name) { return name.replace(/\.[^.]+$/, ''); }
// Nombre de salida Word SIEMPRE con extensión .docx: sin ella Windows
// muestra icono blanco genérico y el archivo «no abre» (reporte 27 dic).
// Quita rutas, extensiones de origen repetidas y caracteres inválidos.
function docxFileName(name) {
  let base = String(name || '').split(/[\\/]/).pop().trim();
  base = base.replace(/\.(pdf|docx?|rtf|odt)$/i, '').trim();
  base = base.replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ')
    .replace(/[. ]+$/, '').trim();
  return (base || 'documento') + '.docx';
}
function esc(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
// XML 1.0 solo admite tab, salto de línea, retorno y caracteres >= 0x20
// (salvo surrogados sueltos y U+FFFE/U+FFFF). El texto extraído de un PDF
// puede traer caracteres de control (ej. factura EPM) que Word rechaza con
// «Carácter xml no válido»: se quitan antes de meter texto en cualquier XML.
function cleanXmlText(s) {
  let out = '';
  for (const ch of String(s)) {
    const cp = ch.codePointAt(0);
    if (cp === 0x9 || cp === 0xA || cp === 0xD) out += ch;
    else if (cp >= 0x20 && cp !== 0xFFFE && cp !== 0xFFFF) out += ch;
    // surrogados sueltos: codePointAt da 0xD800-0xDFFF y for..of los entrega solos
    if (cp >= 0xD800 && cp <= 0xDFFF) out = out.slice(0, -1);
  }
  return out;
}
function xmlEsc(s) {
  return cleanXmlText(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}
// pdf-lib StandardFonts solo soporta WinAnsi: quitamos lo que no cabe
function winAnsi(s) {
  return String(s).replace(/[^\x09\x0A\x0D\x20-\x7E\xA0-\xFF€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]/g, '?');
}
async function fileBytes(file) { return new Uint8Array(await file.arrayBuffer()); }

// Guardar preguntando cada vez: Windows = diálogo nativo; Android = carpeta
// Documentos vía Capacitor Filesystem (+ compartir); web = descarga.
async function saveResult(name, bytes, mime) {
  if (isElectron) {
    const r = await window.pdfApp.saveFile(name, Array.from(bytes));
    return r.saved ? 'Guardado en: ' + r.path : null;
  }
  if (isCapacitor && window.Capacitor.Plugins && window.Capacitor.Plugins.Filesystem) {
    const FS = window.Capacitor.Plugins.Filesystem;
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    const res = await FS.writeFile({ path: name, data: btoa(bin), directory: 'DOCUMENTS', recursive: true });
    return 'Guardado en Documentos: ' + name + (res && res.uri ? '' : '');
  }
  const blob = new Blob([bytes], { type: mime || 'application/octet-stream' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  return 'Descargado: ' + name;
}

// ---------- núcleo PDF (probable sin interfaz) ----------
async function loadPdf(bytes, password) {
  const opts = {};
  if (password !== undefined && password !== null && password !== '') opts.password = password;
  else if (password === '') opts.password = '';
  return PDFDocument.load(bytes, opts);
}
async function mergePdfs(list) { // list: [Uint8Array]
  const out = await PDFDocument.create();
  for (const bytes of list) {
    const doc = await loadPdf(bytes);
    const pages = await out.copyPages(doc, doc.getPageIndices());
    pages.forEach((p) => out.addPage(p));
  }
  return out.save();
}
function parseRanges(text, total) {
  const idx = [];
  for (const part of String(text).split(',')) {
    const t = part.trim(); if (!t) continue;
    const m = t.match(/^(\d+)\s*-\s*(\d+)$/);
    if (m) {
      let a = +m[1], b = +m[2];
      if (a > b) [a, b] = [b, a];
      for (let i = a; i <= b; i++) if (i >= 1 && i <= total) idx.push(i - 1);
    } else if (/^\d+$/.test(t)) {
      const i = +t; if (i >= 1 && i <= total) idx.push(i - 1);
    } else throw new Error('Rango no válido: «' + t + '». Usa por ejemplo 1-3, 5, 8-10.');
  }
  if (!idx.length) throw new Error('No elegiste ninguna página válida (el PDF tiene ' + total + ').');
  return idx;
}
async function extractPages(bytes, indices) {
  const doc = await loadPdf(bytes);
  const out = await PDFDocument.create();
  const pages = await out.copyPages(doc, indices);
  pages.forEach((p) => out.addPage(p));
  return out.save();
}
async function organizePdf(bytes, plan) {
  // plan: [{index, rotate}] en el orden final; las borradas no van
  const doc = await loadPdf(bytes);
  const out = await PDFDocument.create();
  const pages = await out.copyPages(doc, plan.map((p) => p.index));
  pages.forEach((page, i) => {
    const extra = plan[i].rotate || 0;
    if (extra) page.setRotation(degrees(((page.getRotation().angle + extra) % 360 + 360) % 360));
    out.addPage(page);
  });
  return out.save();
}
async function compressLossless(bytes) {
  const doc = await loadPdf(bytes);
  return doc.save({ useObjectStreams: true });
}
async function imagesToPdf(list) { // [{bytes, type}]
  const out = await PDFDocument.create();
  for (const img of list) {
    const embedded = img.type === 'png' ? await out.embedPng(img.bytes) : await out.embedJpg(img.bytes);
    const page = out.addPage([embedded.width, embedded.height]);
    page.drawImage(embedded, { x: 0, y: 0, width: embedded.width, height: embedded.height });
  }
  return out.save();
}
async function protectPdf(bytes, password) {
  const doc = await loadPdf(bytes);
  doc.encrypt({ userPassword: password, ownerPassword: password });
  return doc.save();
}
async function unprotectPdf(bytes, password) {
  // Guardar directo re-cifra (el trailer conserva /Encrypt): se copian las
  // páginas a un documento nuevo, que nace sin contraseña.
  const doc = await loadPdf(bytes, password);
  const out = await PDFDocument.create();
  const pages = await out.copyPages(doc, doc.getPageIndices());
  pages.forEach((p) => out.addPage(p));
  return out.save();
}
async function isEncrypted(bytes) {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  return !!doc.isEncrypted;
}
async function stampImage(bytes, pageIndex, pngBytes, xRatio, yRatio, widthPt) {
  const doc = await loadPdf(bytes);
  const img = await doc.embedPng(pngBytes);
  const page = doc.getPage(pageIndex);
  const { width, height } = page.getSize();
  const w = widthPt || width * 0.35;
  const h = w * (img.height / img.width);
  page.drawImage(img, { x: xRatio * width - w / 2, y: (1 - yRatio) * height - h / 2, width: w, height: h });
  return doc.save();
}
async function stampText(bytes, pageIndex, text, xRatio, yRatio, size) {
  const doc = await loadPdf(bytes);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.getPage(pageIndex);
  const { width, height } = page.getSize();
  page.drawText(winAnsi(text), {
    x: xRatio * width, y: (1 - yRatio) * height,
    size: size || 14, font, color: rgb(0.05, 0.1, 0.35)
  });
  return doc.save();
}
// Texto -> PDF sencillo (para Office->PDF básico)
async function textToPdf(title, lines) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const W = 612, H = 792, M = 54, size = 11, lh = 15;
  let page = doc.addPage([W, H]);
  let y = H - M;
  const newPage = () => { page = doc.addPage([W, H]); y = H - M; };
  if (title) {
    page.drawText(winAnsi(title).slice(0, 90), { x: M, y, size: 16, font: bold, color: rgb(0.11, 0.31, 0.54) });
    y -= 28;
  }
  for (const raw of lines) {
    const wrapped = wrapLine(winAnsi(raw), font, size, W - 2 * M);
    for (const line of wrapped) {
      if (y < M) newPage();
      if (line) page.drawText(line, { x: M, y, size, font, color: rgb(0.1, 0.1, 0.1) });
      y -= lh;
    }
  }
  return doc.save();
}
function wrapLine(text, font, size, maxW) {
  if (!text) return [''];
  const words = text.split(/\s+/);
  const out = []; let cur = '';
  for (const w of words) {
    const test = cur ? cur + ' ' + w : w;
    if (font.widthOfTextAtSize(test, size) > maxW && cur) { out.push(cur); cur = w; }
    else cur = test;
  }
  if (cur) out.push(cur);
  return out.length ? out : [''];
}
// PDF -> Word con formato aproximado: usa tamaño/negrita/posición/color de
// pdf.js para que una factura se parezca (encabezado grande, renglones y
// valores alineados, imágenes en su sitio, colores de letra y tablas
// simples como tabla Word real), no texto corrido tipo bloc de notas.
function matMul(m, n) { // m * n, matrices PDF [a b c d e f]
  return [
    m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
  ];
}
function hexColor(rgbArr) {
  if (!rgbArr || rgbArr.length < 3) return null;
  const c = rgbArr.slice(0, 3).map((v) => {
    const n = v > 1 ? v : v * 255;
    return Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0');
  }).join('').toUpperCase();
  return c === '000000' ? null : c; // negro = color por defecto de Word
}
// Recorre la lista de operadores: color de relleno vigente en cada texto
// mostrado e imágenes pintadas con su posición (matriz de transformación).
function parseOperatorList(ops) {
  const OPS = pdfjsLib.OPS;
  const colored = []; // [{text, color}] en orden de dibujo
  const images = [];  // [{id|inline, x, y, width, height}] y = borde inferior
  let ctm = [1, 0, 0, 1, 0, 0];
  let fill = null;
  let renderMode = 0; // 3 = texto invisible (capa OCR sobre texto visible)
  const stack = [];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i];
    const args = ops.argsArray[i] || [];
    if (fn === OPS.save) stack.push({ ctm: ctm.slice(), fill, renderMode });
    else if (fn === OPS.restore) { const s = stack.pop(); if (s) { ctm = s.ctm; fill = s.fill; renderMode = s.renderMode; } }
    else if (fn === OPS.transform) ctm = matMul(ctm, args);
    else if (fn === OPS.setTextRenderingMode) renderMode = args[0];
    else if (fn === OPS.setFillRGBColor) fill = hexColor(Array.from(args));
    else if (fn === OPS.setFillGray) { const g = args[0]; fill = hexColor([g, g, g]); }
    else if (fn === OPS.setFillCMYKColor) {
      const [c, m, y, k] = args;
      fill = hexColor([(1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k)]);
    } else if (fn === OPS.setFillColor || fn === OPS.setFillColorN) {
      const a = Array.from(args);
      if (a.length === 1) fill = hexColor([a[0], a[0], a[0]]);
      else if (a.length >= 3) fill = hexColor(a.slice(0, 3));
    } else if (fn === OPS.showText || fn === OPS.showSpacedText ||
               fn === OPS.nextLineShowText || fn === OPS.nextLineSetSpacingShowText) {
      const glyphs = Array.isArray(args[0]) ? args[0] : (Array.isArray(args[1]) ? args[1] : []);
      const text = glyphs.map((g) => (g && typeof g === 'object' ? (g.unicode || '') : '')).join('');
      if (text) colored.push({ text: cleanXmlText(text), color: fill, invisible: renderMode === 3 });
    } else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject ||
               fn === OPS.paintImageXObjectRepeat) {
      // la imagen se pinta en el cuadrado unidad transformado por la CTM
      const corners = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([x, y]) => [
        ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5],
      ]);
      const xs = corners.map((c) => c[0]), ys = corners.map((c) => c[1]);
      const box = {
        x: Math.min(...xs), y: Math.min(...ys),
        width: Math.max(...xs) - Math.min(...xs),
        height: Math.max(...ys) - Math.min(...ys),
      };
      if (fn === OPS.paintInlineImageXObject) images.push({ inline: args[0], ...box });
      else images.push({ id: args[0], ...box });
    }
  }
  return { colored, images };
}
// Asigna a cada fragmento de texto el color con que se dibujó, emparejando
// en orden los fragmentos de la lista de operadores con los de getTextContent.
function assignColors(segs, colored) {
  const norm = (s) => s.replace(/\s+/g, '');
  let p = 0;
  for (const seg of segs) {
    const target = norm(seg.text);
    if (!target) continue;
    let acc = '', color = null, used = 0, invisible = false;
    while (p + used < colored.length && acc.length < target.length) {
      const frag = norm(colored[p + used].text);
      if (!frag) { used++; continue; }
      if (target.startsWith(acc + frag) || (acc + frag).startsWith(target)) {
        if (color === null) color = colored[p + used].color;
        if (colored[p + used].invisible) invisible = true;
        acc += frag; used++;
      } else break;
    }
    if (acc && (target.startsWith(acc) || acc.startsWith(target))) {
      seg.color = color;
      seg.invisible = invisible;
      p += used;
    } else {
      // desincronizado: busca el fragmento unos pasos adelante
      for (let q = p; q < Math.min(colored.length, p + 8); q++) {
        if (norm(colored[q].text) === target) { seg.color = colored[q].color; seg.invisible = !!colored[q].invisible; p = q + 1; break; }
      }
    }
  }
}
async function imageObjToPng(img) {
  if (!img || !img.width || !img.height) return null;
  const maxSide = 1600;
  const scale = Math.min(1, maxSide / Math.max(img.width, img.height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(img.width * scale));
  canvas.height = Math.max(1, Math.round(img.height * scale));
  const ctx = canvas.getContext('2d');
  if (img.bitmap) {
    ctx.drawImage(img.bitmap, 0, 0, canvas.width, canvas.height);
  } else if (img.data) {
    const src = document.createElement('canvas');
    src.width = img.width; src.height = img.height;
    const sctx = src.getContext('2d');
    const rgba = sctx.createImageData(img.width, img.height);
    const d = img.data, out = rgba.data, n = img.width * img.height;
    const kind = img.kind;
    for (let i = 0; i < n; i++) {
      if (kind === 3) { // RGBA 32bpp
        out.set(d.subarray(i * 4, i * 4 + 4), i * 4);
      } else if (kind === 2) { // RGB 24bpp
        out[i * 4] = d[i * 3]; out[i * 4 + 1] = d[i * 3 + 1]; out[i * 4 + 2] = d[i * 3 + 2]; out[i * 4 + 3] = 255;
      } else { // gris / 1bpp aproximado
        const v = d[i] !== undefined ? d[i] : 255;
        out[i * 4] = out[i * 4 + 1] = out[i * 4 + 2] = v; out[i * 4 + 3] = 255;
      }
    }
    sctx.putImageData(rgba, 0, 0);
    ctx.drawImage(src, 0, 0, canvas.width, canvas.height);
  } else return null;
  const blob = await new Promise((r) => canvas.toBlob(r, 'image/png'));
  if (!blob) return null;
  return new Uint8Array(await blob.arrayBuffer());
}
async function extractPageImages(page, boxes, view) {
  const out = [];
  const seenBoxes = [];
  for (const box of boxes.slice(0, 50)) {
    if (box.width < 4 || box.height < 4) continue;
    // misma imagen pintada dos veces en el mismo sitio (logo + máscara,
    // doble capa): en el Word salía duplicada
    const dup = seenBoxes.some((b) =>
      Math.abs(b.x - box.x) <= 2 && Math.abs(b.y - box.y) <= 2 &&
      Math.abs(b.width - box.width) <= 2 && Math.abs(b.height - box.height) <= 2);
    if (dup) continue;
    seenBoxes.push(box);
    // imagen de fondo a página completa (escaneo): no duplicarla en el Word
    if (box.width > view.width * 0.92 && box.height > view.height * 0.92) continue;
    let img = box.inline || null;
    if (!img && box.id) {
      img = await new Promise((res) => {
        try { page.objs.get(box.id, (o) => res(o || null)); } catch (e) { res(null); }
      });
    }
    const png = await imageObjToPng(img).catch(() => null);
    // solo PNG de verdad: un medio inválido hace que Word rechace el .docx
    if (png && png.length > 8 && png[0] === 0x89 && png[1] === 0x50 && png[2] === 0x4E && png[3] === 0x47)
      out.push({ png, x: box.x, y: box.y, width: box.width, height: box.height });
  }
  return out;
}
async function extractFormattedPages(bytes, onProgress) {
  const doc = await pdfjsDoc(bytes);
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const view = page.getViewport({ scale: 1 });
    let parsed = { colored: [], images: [] };
    try { parsed = parseOperatorList(await page.getOperatorList()); } catch (e) { /* sin operadores */ }
    const tc = await page.getTextContent();
    let segs = [];
    for (const item of tc.items) {
      if (!item.str || !item.str.trim()) continue;
      const tr = item.transform || [1, 0, 0, 1, 0, 0];
      // texto rotado (membrete lateral vertical, marca de agua diagonal):
      // no va en el flujo, salía como fragmentos sueltos entre renglones
      const ang = Math.abs(Math.atan2(tr[1], tr[0]) * 180 / Math.PI);
      if (ang > 12 && ang < 168) continue;
      // fuera de la página o microscópico (capas ocultas de control)
      if (tr[4] < -20 || tr[4] > view.width + 20 || tr[5] < -20 || tr[5] > view.height + 20) continue;
      const rawSize = Math.hypot(tr[2], tr[3]) || Math.abs(tr[0]) || 11;
      if (rawSize < 3) continue;
      const size = Math.max(6, rawSize);
      const style = (tc.styles && tc.styles[item.fontName]) || {};
      let realName = '';
      try { const f = page.commonObjs.get(item.fontName); realName = (f && f.name) || ''; } catch (e) { /* fuente sin resolver */ }
      const fontInfo = realName + ' ' + String(item.fontName || '') + ' ' + String(style.fontFamily || '');
      segs.push({
        text: cleanXmlText(item.str), x: tr[4], y: tr[5],
        width: item.width || 0, size, color: null,
        bold: /bold|black|heavy|semibold|demi/i.test(fontInfo),
        italic: /italic|oblique/i.test(fontInfo),
      });
    }
    assignColors(segs, parsed.colored);
    // Doble capa (visible + OCR invisible con el mismo texto, típico de
    // cartas bancarias): fuera la invisible SOLO si tiene gemela visible;
    // en un escaneo con OCR la invisible es el único texto y se conserva.
    const normTxt = (t) => t.replace(/\s+/g, ' ').trim().toLowerCase();
    const visibleTexts = new Set(segs.filter((x) => !x.invisible).map((x) => normTxt(x.text)));
    segs = segs.filter((x) => !(x.invisible && visibleTexts.has(normTxt(x.text))));
    // Duplicados visibles (mismo texto dibujado dos veces casi en el mismo
    // sitio): se queda el de más arriba, el otro sobra.
    segs.sort((a, b) => (b.y - a.y) || (a.x - b.x));
    const kept = [];
    for (const seg of segs) {
      const dup = kept.some((k) => normTxt(k.text) === normTxt(seg.text) &&
        Math.abs(k.y - seg.y) <= Math.max(k.size, seg.size) * 1.8 &&
        Math.abs(k.x - seg.x) <= 60);
      if (!dup) kept.push(seg);
    }
    segs = kept;
    const images = await extractPageImages(page, parsed.images, view);
    // agrupar por renglón (Y parecida), ordenados de arriba abajo y por X
    segs.sort((a, b) => (b.y - a.y) || (a.x - b.x));
    const lines = [];
    for (const s of segs) {
      const line = lines.find((l) => Math.abs(l.y - s.y) <= Math.max(2, s.size * 0.35));
      if (line) { line.segs.push(s); line.size = Math.max(line.size, s.size); }
      else lines.push({ y: s.y, size: s.size, segs: [s] });
    }
    for (const l of lines) l.segs.sort((a, b) => a.x - b.x);
    lines.sort((a, b) => b.y - a.y);
    // renglón repetido pegado al anterior (segunda capa desplazada un
    // renglón): fuera la copia; filas de tabla iguales van más lejos en Y
    const lineText = (l) => l.segs.map((x) => x.text).join(' ').replace(/\s+/g, ' ').trim().toLowerCase();
    for (let li = lines.length - 1; li > 0; li--) {
      const a = lines[li - 1], b = lines[li];
      if (lineText(a) && lineText(a) === lineText(b) &&
          a.y - b.y <= Math.max(a.size, b.size) * 2.2) lines.splice(li, 1);
    }
    pages.push({ width: view.width, height: view.height, lines, images });
    if (onProgress) onProgress(i, doc.numPages);
  }
  return pages;
}
function docxRun(seg) {
  const half = Math.max(12, Math.min(96, Math.round(seg.size * 2)));
  const rPr = '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
    (seg.bold ? '<w:b/>' : '') + (seg.italic ? '<w:i/>' : '') +
    (seg.color ? '<w:color w:val="' + seg.color + '"/>' : '') +
    '<w:sz w:val="' + half + '"/><w:szCs w:val="' + half + '"/></w:rPr>';
  return '<w:r>' + rPr + '<w:t xml:space="preserve">' + xmlEsc(seg.text) + '</w:t></w:r>';
}
function lineToPara(page, line, prev) {
  const M = 54; // margen Word aprox. en puntos
  let after = 40; // twips
  if (prev) {
    const gap = prev.y - line.y;
    if (gap > line.size * 2.2) after = 240;
    else if (gap > line.size * 1.6) after = 140;
  }
  const first = line.segs[0];
  const last = line.segs[line.segs.length - 1];
  const lineEnd = last.x + (last.width || 0);
  const center = (first.x + lineEnd) / 2;
  let jc = '';
  if (line.segs.length === 1 && Math.abs(center - page.width / 2) < page.width * 0.08 && first.x > M + 30) jc = 'center';
  else if (first.x > page.width * 0.55 && lineEnd > page.width - M - 40) jc = 'right';
  // columnas: huecos grandes en X -> tabulaciones en la posición real
  const tabs = [];
  let runs = '';
  line.segs.forEach((seg, idx) => {
    if (idx > 0) {
      const prevSeg = line.segs[idx - 1];
      const gapX = seg.x - (prevSeg.x + (prevSeg.width || 0));
      if (gapX > 18) {
        const pos = Math.max(200, Math.round((seg.x - M) * 20));
        tabs.push(pos);
        runs += '<w:r><w:tab/></w:r>';
      } else if (!/\s$/.test(prevSeg.text) && !/^\s/.test(seg.text)) {
        runs += docxRun({ text: ' ', size: seg.size, bold: seg.bold, italic: seg.italic, color: seg.color });
      }
    }
    runs += docxRun(seg);
  });
  const tabsXml = tabs.length
    ? '<w:tabs>' + tabs.map((p) => '<w:tab w:val="left" w:pos="' + p + '"/>').join('') + '</w:tabs>' : '';
  const indent = (!jc && first.x > M + 24 && !tabs.length)
    ? '<w:ind w:left="' + Math.round((first.x - M) * 20) + '"/>' : '';
  return '<w:p><w:pPr>' + tabsXml + indent +
    '<w:spacing w:after="' + after + '" w:line="276" w:lineRule="auto"/>' +
    (jc ? '<w:jc w:val="' + jc + '"/>' : '') + '</w:pPr>' + runs + '</w:p>';
}
// Tabla simple: 3+ renglones seguidos con 2+ columnas cuyos inicios en X
// se repiten alineados. Devuelve {rows, cols} o null.
function detectTable(lines, start) {
  const first = lines[start];
  if (!first || first.segs.length < 2) return null;
  const cols = first.segs.map((s) => s.x);
  if (cols.some((x, i) => i > 0 && x - cols[i - 1] < 24)) return null;
  const rows = [first];
  for (let i = start + 1; i < lines.length; i++) {
    const line = lines[i];
    const prevLine = rows[rows.length - 1];
    if (prevLine.y - line.y > Math.max(30, line.size * 3)) break;
    if (line.segs.length < 2 || line.segs.length > cols.length + 1) break;
    const mapped = line.segs.map((s) => {
      let best = -1, bestDist = 14;
      cols.forEach((cx, ci) => { const d = Math.abs(s.x - cx); if (d < bestDist) { bestDist = d; best = ci; } });
      return best;
    });
    if (mapped.some((c) => c < 0)) break;
    if (new Set(mapped).size < 2) break;
    rows.push(line);
  }
  return rows.length >= 3 ? { rows, cols } : null;
}
function tableToXml(page, table) {
  const M = 54;
  const textW = 10080; // twips: carta menos márgenes de 1080
  const colW = table.cols.map((cx, i) => {
    const next = i + 1 < table.cols.length ? table.cols[i + 1] : page.width - M;
    return Math.max(600, Math.round((next - cx) * 20));
  });
  const total = colW.reduce((a, b) => a + b, 0);
  const widths = colW.map((w) => Math.round(w * textW / total));
  const border = '<w:tblBorders>' +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
      .map((b) => '<w:' + b + ' w:val="single" w:sz="4" w:space="0" w:color="B0B0B0"/>').join('') +
    '</w:tblBorders>';
  let xml = '<w:tbl><w:tblPr><w:tblW w:w="' + textW + '" w:type="dxa"/>' + border +
    '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' +
    widths.map((w) => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>';
  for (const line of table.rows) {
    const cells = table.cols.map(() => []);
    for (const seg of line.segs) {
      let best = 0, bestDist = Infinity;
      table.cols.forEach((cx, ci) => { const d = Math.abs(seg.x - cx); if (d < bestDist) { bestDist = d; best = ci; } });
      cells[best].push(seg);
    }
    xml += '<w:tr>' + cells.map((segs, ci) => {
      const runs = segs.map((seg, idx) => {
        const space = idx > 0 && !/\s$/.test(segs[idx - 1].text) && !/^\s/.test(seg.text)
          ? docxRun({ text: ' ', size: seg.size, bold: seg.bold, italic: seg.italic, color: seg.color }) : '';
        return space + docxRun(seg);
      }).join('');
      return '<w:tc><w:tcPr><w:tcW w:w="' + widths[ci] + '" w:type="dxa"/></w:tcPr>' +
        '<w:p><w:pPr><w:spacing w:after="20" w:line="276" w:lineRule="auto"/></w:pPr>' +
        runs + '</w:p></w:tc>';
    }).join('') + '</w:tr>';
  }
  return xml + '</w:tbl><w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>';
}
function imageToPara(img, relId) {
  const maxW = 504; // puntos de texto útil en carta con márgenes de 54
  const maxH = 648; // 9 pulgadas: una imagen altísima desborda la página
  const scale = Math.min(1, maxW / img.width, maxH / img.height);
  const cx = Math.round(img.width * scale * 12700);
  const cy = Math.round(img.height * scale * 12700);
  return '<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:drawing>' +
    '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
    '<wp:docPr id="' + relId + '" name="Imagen ' + relId + '"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:nvPicPr><pic:cNvPr id="' + relId + '" name="imagen' + relId + '.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdImg' + relId + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}
function formattedPageToParas(page, imageRelIds) {
  // bloques en orden de lectura: renglones/tablas e imágenes por su Y
  const blocks = [];
  let i = 0;
  while (i < page.lines.length) {
    const table = detectTable(page.lines, i);
    if (table) {
      blocks.push({ top: table.rows[0].y + table.rows[0].size, xml: tableToXml(page, table) });
      i += table.rows.length;
    } else {
      const line = page.lines[i];
      blocks.push({ top: line.y + line.size, line });
      i++;
    }
  }
  (page.images || []).forEach((img, idx) => {
    blocks.push({ top: img.y + img.height, image: img, relId: imageRelIds[idx] });
  });
  blocks.sort((a, b) => b.top - a.top);
  const paras = [];
  let prevLine = null;
  for (const block of blocks) {
    if (block.image) paras.push(imageToPara(block.image, block.relId));
    else if (block.xml) { paras.push(block.xml); prevLine = null; }
    else { paras.push(lineToPara(page, block.line, prevLine)); prevLine = block.line; }
  }
  return paras;
}
async function formattedPagesToDocx(pages) {
  // numerar imágenes de todas las páginas para sus relaciones
  let relCounter = 0;
  const pageRelIds = pages.map((page) => (page.images || []).map(() => ++relCounter));
  let paras = [];
  pages.forEach((page, i) => {
    if (i > 0) paras.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    paras = paras.concat(formattedPageToParas(page, pageRelIds[i]));
  });
  if (!paras.length) paras.push('<w:p><w:r><w:t xml:space="preserve"></w:t></w:r></w:p>');
  const documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
    ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>' +
    paras.join('') +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/></w:sectPr>' +
    '</w:body></w:document>';
  const zip = new JSZip();
  const hasImages = relCounter > 0;
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    (hasImages ? '<Default Extension="png" ContentType="image/png"/>' : '') +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', documentXml);
  if (hasImages) {
    let rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    let n = 0;
    for (const page of pages) {
      for (const img of page.images || []) {
        n++;
        zip.file('word/media/imagen' + n + '.png', img.png);
        rels += '<Relationship Id="rIdImg' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/imagen' + n + '.png"/>';
      }
    }
    zip.file('word/_rels/document.xml.rels', rels + '</Relationships>');
  }
  return zip.generateAsync({ type: 'uint8array' });
}
async function pdfToDocx(bytes, onProgress) {
  const pages = await extractFormattedPages(bytes, onProgress);
  const hasText = pages.some((p) => p.lines.length);
  if (!hasText) throw new Error('Este PDF no trae texto (parece escaneado). Primero usa OCR escaneados.');
  return formattedPagesToDocx(pages);
}
// compatibilidad: texto plano por páginas (pruebas y respaldo)
async function textPagesToDocx(pagesText) {
  const pages = pagesText.map((t) => ({
    width: 612, height: 792,
    lines: cleanXmlText(t).split('\n').map((line, i) => ({
      y: 740 - i * 16, size: 11,
      segs: line ? [{ text: line, x: 54, width: 400, size: 11, bold: false, italic: false }] : [],
    })).filter((l) => l.segs.length),
  }));
  return formattedPagesToDocx(pages);
}

// ---------- pdf.js: render y texto ----------
async function pdfjsDoc(bytes) {
  return pdfjsLib.getDocument({ data: bytes.slice() }).promise;
}
async function renderPageCanvas(bytes, pageNum, scale) {
  const doc = await pdfjsDoc(bytes);
  const page = await doc.getPage(pageNum);
  const viewport = page.getViewport({ scale: scale || 1.5 });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
  return canvas;
}
async function extractTextPages(bytes, onProgress) {
  const doc = await pdfjsDoc(bytes);
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const tc = await page.getTextContent();
    let text = '', lastY = null;
    for (const item of tc.items) {
      const y = item.transform ? Math.round(item.transform[5]) : null;
      if (lastY !== null && y !== null && Math.abs(y - lastY) > 2) text += '\n';
      text += item.str + (item.hasEOL ? '\n' : ' ');
      lastY = y;
    }
    pages.push(cleanXmlText(text).replace(/[ \t]+\n/g, '\n').trim());
    if (onProgress) onProgress(i, doc.numPages);
  }
  return pages;
}
async function pdfToImages(bytes, format, scale, onProgress) {
  const doc = await pdfjsDoc(bytes);
  const out = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: scale || 2 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    const blob = await new Promise((r) => canvas.toBlob(r, format === 'png' ? 'image/png' : 'image/jpeg', 0.92));
    out.push({ name: 'pagina-' + i + '.' + (format === 'png' ? 'png' : 'jpg'), bytes: new Uint8Array(await blob.arrayBuffer()) });
    if (onProgress) onProgress(i, doc.numPages);
  }
  return out;
}
async function compressStrong(bytes, quality, scale, onProgress) {
  const doc = await pdfjsDoc(bytes);
  const out = await PDFDocument.create();
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const vp1 = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: scale || 1.4 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    const blob = await new Promise((r) => canvas.toBlob(r, 'image/jpeg', quality || 0.65));
    const img = await out.embedJpg(new Uint8Array(await blob.arrayBuffer()));
    const p = out.addPage([vp1.width, vp1.height]);
    p.drawImage(img, { x: 0, y: 0, width: vp1.width, height: vp1.height });
    if (onProgress) onProgress(i, doc.numPages);
  }
  return out.save({ useObjectStreams: true });
}
async function ocrPdf(bytes, onProgress) {
  const doc = await pdfjsDoc(bytes);
  const texts = [];
  const worker = await Tesseract.createWorker('spa', 1, {
    workerPath: 'vendor/ocr/worker.min.js',
    corePath: 'vendor/ocr/tesseract-core-simd-lstm.wasm.js',
    langPath: 'vendor/ocr',
    gzip: true,
    logger: (m) => { if (onProgress && m.status === 'recognizing text') onProgress(m.progress); }
  });
  try {
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      const viewport = page.getViewport({ scale: 2.2 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      const { data } = await worker.recognize(canvas);
      texts.push(data.text.trim());
      if (onProgress) onProgress(i, doc.numPages, true);
    }
  } finally { await worker.terminate(); }
  return texts;
}

// ---------- herramientas ----------
const TOOLS = [
  { id: 'unir', emoji: '🧩', name: 'Unir PDF', hint: 'Varios PDF en uno solo', accept: '.pdf', multiple: true },
  { id: 'separar', emoji: '✂️', name: 'Separar PDF', hint: 'Extrae páginas o rangos', accept: '.pdf' },
  { id: 'comprimir', emoji: '🗜️', name: 'Comprimir PDF', hint: 'Que pese menos', accept: '.pdf' },
  { id: 'organizar', emoji: '🗂️', name: 'Organizar páginas', hint: 'Rotar, mover y borrar', accept: '.pdf' },
  { id: 'img2pdf', emoji: '🖼️', name: 'Imágenes a PDF', hint: 'JPG o PNG a PDF', accept: 'image/jpeg,image/png', multiple: true },
  { id: 'pdf2img', emoji: '📸', name: 'PDF a imágenes', hint: 'Cada página como JPG/PNG', accept: '.pdf' },
  { id: 'texto', emoji: '🔤', name: 'Extraer texto', hint: 'El texto del PDF a .txt', accept: '.pdf' },
  { id: 'proteger', emoji: '🔒', name: 'Proteger con clave', hint: 'Poner o quitar contraseña', accept: '.pdf' },
  { id: 'firmar', emoji: '✍️', name: 'Firmar PDF', hint: 'Dibuja tu firma y colócala', accept: '.pdf' },
  { id: 'escribir', emoji: '⌨️', name: 'Escribir en el PDF', hint: 'Texto sobre la página', accept: '.pdf' },
  { id: 'ocr', emoji: '👁️', name: 'OCR escaneados', hint: 'Leer texto de fotos/escaneos', accept: '.pdf', badge: 'Básico' },
  { id: 'pdf2word', emoji: '📝', name: 'PDF a Word', hint: 'Texto editable en .docx', accept: '.pdf', badge: 'Básico' },
  { id: 'office2pdf', emoji: '📊', name: 'Office a PDF', hint: 'Word, Excel o PowerPoint', accept: '.docx,.xlsx,.pptx', badge: 'Básico' }
];

let currentTool = null;
let currentFiles = [];   // File[]
let thumbsState = null;  // organizar
let stampState = null;   // firmar / escribir

function setStatus(msg, kind) {
  const el = $('#status');
  el.className = kind || '';
  el.textContent = msg;
  el.classList.remove('hidden');
}
function clearStatus() { $('#status').classList.add('hidden'); $('#result').classList.add('hidden'); }

function buildMenu() {
  const grid = $('#tools-grid');
  grid.innerHTML = '';
  for (const t of TOOLS) {
    const b = document.createElement('button');
    b.className = 'tool-card';
    b.innerHTML = '<span class="tool-emoji">' + t.emoji + '</span>' +
      '<span class="tool-name">' + esc(t.name) + '</span>' +
      '<span class="tool-hint">' + esc(t.hint) + '</span>' +
      (t.badge ? '<span class="tool-badge">' + esc(t.badge) + '</span>' : '');
    b.onclick = () => openTool(t);
    grid.appendChild(b);
  }
}

function openTool(tool) {
  currentTool = tool;
  currentFiles = [];
  thumbsState = null; stampState = null;
  $('#view-menu').classList.add('hidden');
  $('#view-tool').classList.remove('hidden');
  $('#btn-back').classList.remove('hidden');
  $('#tool-title').textContent = tool.emoji + ' ' + tool.name;
  $('#tool-desc').textContent = toolDesc(tool.id);
  const input = $('#file-input');
  input.accept = tool.accept;
  input.multiple = !!tool.multiple;
  input.value = '';
  $('#drop-text').innerHTML = (tool.multiple ? 'Toca para elegir archivos' : 'Toca para elegir el archivo') +
    '<br><span>o arrástralos aquí</span>';
  renderFileList();
  buildOptions();
  $('#thumbs').classList.add('hidden');
  $('#thumbs').innerHTML = '';
  clearStatus();
  updateProcessBtn();
  window.scrollTo(0, 0);
}
function closeTool() {
  currentTool = null; currentFiles = [];
  $('#view-tool').classList.add('hidden');
  $('#view-menu').classList.remove('hidden');
  $('#btn-back').classList.add('hidden');
  window.scrollTo(0, 0);
}
function toolDesc(id) {
  return {
    unir: 'Elige dos o más PDF y únelos en el orden de la lista. Puedes subir o bajar cada uno.',
    separar: 'Escribe las páginas que quieres en un PDF nuevo, por ejemplo: 1-3, 5, 8-10.',
    comprimir: 'Reduce el peso del PDF. El modo fuerte convierte las páginas en imagen: comprime más, pero el texto deja de ser seleccionable.',
    organizar: 'Toca las flechas para mover páginas, ⟳ para rotar y 🗑 para borrar. Al final pulsa Procesar.',
    img2pdf: 'Elige imágenes JPG o PNG; cada una será una página del PDF, en el orden de la lista.',
    pdf2img: 'Convierte cada página en imagen. Si es más de una, se guarda un ZIP con todas.',
    texto: 'Extrae el texto que el PDF ya trae y lo guarda como archivo .txt.',
    proteger: 'Pon una contraseña al PDF, o quítala si ya la sabes.',
    firmar: 'Dibuja tu firma, elige la página y toca el lugar donde va.',
    escribir: 'Escribe un texto, elige la página y toca el lugar donde va.',
    ocr: 'Para PDF escaneados o fotos sin texto. Lee el texto en español con reconocimiento local. Puede tardar según las páginas.',
    pdf2word: 'Crea un Word (.docx) con formato aproximado: tamaños, negritas, colores de letra, imágenes y tablas simples. No es copia fiel del diseño.',
    office2pdf: 'Convierte Word, Excel o PowerPoint a PDF con su texto. Es básico: no copia el diseño, colores ni imágenes.'
  }[id] || '';
}

function renderFileList() {
  const list = $('#file-list');
  list.innerHTML = '';
  currentFiles.forEach((f, i) => {
    const div = document.createElement('div');
    div.className = 'file-item';
    div.innerHTML = '<span class="fname">' + esc(f.name) + '</span><span class="fmeta">' + fmtSize(f.size) + '</span>';
    if (currentTool.multiple) {
      const up = document.createElement('button'); up.textContent = '↑'; up.title = 'Subir';
      up.onclick = () => { if (i > 0) { [currentFiles[i - 1], currentFiles[i]] = [currentFiles[i], currentFiles[i - 1]]; renderFileList(); } };
      const dn = document.createElement('button'); dn.textContent = '↓'; dn.title = 'Bajar';
      dn.onclick = () => { if (i < currentFiles.length - 1) { [currentFiles[i + 1], currentFiles[i]] = [currentFiles[i], currentFiles[i + 1]]; renderFileList(); } };
      div.append(up, dn);
    }
    const del = document.createElement('button'); del.textContent = '✕'; del.title = 'Quitar';
    del.onclick = () => { currentFiles.splice(i, 1); renderFileList(); onFilesChanged(); };
    div.appendChild(del);
    list.appendChild(div);
  });
}
function updateProcessBtn() {
  const btn = $('#btn-process');
  const need = currentTool && currentTool.multiple ? 1 : 1;
  btn.classList.toggle('hidden', !(currentTool && currentFiles.length >= need));
  btn.textContent = processLabel();
}
function processLabel() {
  if (!currentTool) return 'Procesar';
  return {
    unir: 'Unir y guardar', separar: 'Separar y guardar', comprimir: 'Comprimir y guardar',
    organizar: 'Guardar PDF organizado', img2pdf: 'Crear PDF y guardar', pdf2img: 'Convertir y guardar',
    texto: 'Extraer y guardar .txt', proteger: 'Aplicar y guardar', firmar: 'Firmar y guardar',
    escribir: 'Escribir y guardar', ocr: 'Leer texto (OCR) y guardar', pdf2word: 'Crear Word y guardar',
    office2pdf: 'Crear PDF y guardar'
  }[currentTool.id] || 'Procesar';
}

let radioState = {};
function radioRow(key, options, def) {
  radioState[key] = def;
  const row = document.createElement('div');
  row.className = 'radio-row';
  options.forEach(([val, label]) => {
    const b = document.createElement('button');
    b.type = 'button'; b.textContent = label;
    if (val === def) b.classList.add('sel');
    b.onclick = () => { radioState[key] = val; row.querySelectorAll('button').forEach((x) => x.classList.remove('sel')); b.classList.add('sel'); };
    row.appendChild(b);
  });
  return row;
}
function field(labelText, el) {
  const l = document.createElement('label');
  l.textContent = labelText;
  l.appendChild(el);
  return l;
}
function textInput(id, placeholder, type) {
  const i = document.createElement('input');
  i.type = type || 'text'; i.id = id; i.placeholder = placeholder || '';
  return i;
}

function buildOptions() {
  const box = $('#tool-options');
  box.innerHTML = '';
  radioState = {};
  const id = currentTool.id;
  if (id === 'separar') {
    box.append(field('Páginas a extraer (ejemplo: 1-3, 5)', textInput('opt-ranges', '1-3, 5')));
  } else if (id === 'comprimir') {
    box.append(field('Modo', radioRow('compress', [['suave', 'Sin perder calidad'], ['fuerte', 'Fuerte (imagen)']], 'suave')));
  } else if (id === 'pdf2img') {
    box.append(field('Formato', radioRow('imgfmt', [['jpg', 'JPG'], ['png', 'PNG']], 'jpg')));
  } else if (id === 'proteger') {
    box.append(field('¿Qué quieres hacer?', radioRow('protect', [['poner', 'Poner contraseña'], ['quitar', 'Quitar contraseña']], 'poner')));
    box.append(field('Contraseña', textInput('opt-pass', 'Escribe la contraseña', 'password')));
  } else if (id === 'escribir') {
    box.append(field('Texto a escribir', textInput('opt-text', 'Ejemplo: Revisado')));
    box.append(field('Tamaño', radioRow('textsize', [['12', 'Pequeño'], ['16', 'Mediano'], ['24', 'Grande']], '16')));
  } else if (id === 'firmar') {
    const wrap = document.createElement('div');
    wrap.innerHTML = '<label>Dibuja tu firma aquí</label>';
    const canvas = document.createElement('canvas');
    canvas.id = 'sig-pad'; canvas.width = 640; canvas.height = 300;
    wrap.appendChild(canvas);
    const clear = document.createElement('button');
    clear.type = 'button'; clear.textContent = '🧹 Borrar firma';
    clear.style.cssText = 'margin-top:8px;padding:10px 14px;border-radius:10px;border:1px solid var(--border);background:var(--card);color:var(--text);cursor:pointer;font-weight:600';
    clear.onclick = () => canvas.getContext('2d').clearRect(0, 0, canvas.width, canvas.height);
    wrap.appendChild(clear);
    box.appendChild(wrap);
    setupSigPad(canvas);
  }
  if (id === 'firmar' || id === 'escribir') {
    const pv = document.createElement('div');
    pv.id = 'stamp-area';
    box.appendChild(pv);
  }
}
function setupSigPad(canvas) {
  const ctx = canvas.getContext('2d');
  ctx.lineWidth = 4; ctx.lineCap = 'round'; ctx.strokeStyle = '#102a52';
  let drawing = false, last = null;
  const pos = (e) => {
    const r = canvas.getBoundingClientRect();
    return { x: (e.clientX - r.left) * canvas.width / r.width, y: (e.clientY - r.top) * canvas.height / r.height };
  };
  canvas.addEventListener('pointerdown', (e) => { drawing = true; last = pos(e); canvas.setPointerCapture(e.pointerId); });
  canvas.addEventListener('pointermove', (e) => {
    if (!drawing) return;
    const p = pos(e);
    ctx.beginPath(); ctx.moveTo(last.x, last.y); ctx.lineTo(p.x, p.y); ctx.stroke();
    last = p;
  });
  canvas.addEventListener('pointerup', () => { drawing = false; });
}

async function onFilesChanged() {
  updateProcessBtn();
  clearStatus();
  if (!currentFiles.length || !currentTool) return;
  if (currentTool.id === 'organizar') await buildThumbs();
  if (currentTool.id === 'firmar' || currentTool.id === 'escribir') await buildStampPreview();
}

async function buildThumbs() {
  const bytes = await fileBytes(currentFiles[0]);
  const doc = await pdfjsDoc(bytes);
  thumbsState = [];
  const box = $('#thumbs');
  box.innerHTML = '';
  box.classList.remove('hidden');
  setStatus('Cargando miniaturas… (' + doc.numPages + ' páginas)');
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: 0.45 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    thumbsState.push({ index: i - 1, rotate: 0, deleted: false, img: canvas.toDataURL('image/jpeg', 0.8) });
  }
  clearStatus();
  renderThumbs();
}
function renderThumbs() {
  const box = $('#thumbs');
  box.innerHTML = '';
  thumbsState.forEach((t, pos) => {
    const div = document.createElement('div');
    div.className = 'thumb' + (t.deleted ? ' deleted' : '');
    div.innerHTML = '<img alt="Página ' + (t.index + 1) + '"><div>Página ' + (t.index + 1) + (t.rotate ? ' · ' + t.rotate + '°' : '') + '</div>';
    div.querySelector('img').src = t.img;
    div.querySelector('img').style.transform = 'rotate(' + t.rotate + 'deg)';
    const btns = document.createElement('div'); btns.className = 'tbtns';
    const mk = (label, title, fn) => { const b = document.createElement('button'); b.textContent = label; b.title = title; b.onclick = fn; return b; };
    btns.append(
      mk('←', 'Mover antes', () => { if (pos > 0) { [thumbsState[pos - 1], thumbsState[pos]] = [thumbsState[pos], thumbsState[pos - 1]]; renderThumbs(); } }),
      mk('→', 'Mover después', () => { if (pos < thumbsState.length - 1) { [thumbsState[pos + 1], thumbsState[pos]] = [thumbsState[pos], thumbsState[pos + 1]]; renderThumbs(); } }),
      mk('⟳', 'Rotar 90°', () => { t.rotate = (t.rotate + 90) % 360; renderThumbs(); }),
      mk(t.deleted ? '↩' : '🗑', t.deleted ? 'Restaurar' : 'Borrar', () => { t.deleted = !t.deleted; renderThumbs(); })
    );
    div.appendChild(btns);
    box.appendChild(div);
  });
}

async function buildStampPreview() {
  const bytes = await fileBytes(currentFiles[0]);
  const doc = await pdfjsDoc(bytes);
  stampState = { bytes, page: 1, total: doc.numPages, x: 0.5, y: 0.8 };
  const area = $('#stamp-area');
  area.innerHTML = '';
  const label = document.createElement('label');
  label.textContent = 'Página y lugar (toca la página para ubicar)';
  const sel = document.createElement('select');
  sel.id = 'stamp-page';
  for (let i = 1; i <= doc.numPages; i++) {
    const o = document.createElement('option'); o.value = i; o.textContent = 'Página ' + i; sel.appendChild(o);
  }
  label.appendChild(sel);
  area.appendChild(label);
  const pv = document.createElement('div');
  pv.id = 'page-preview';
  pv.innerHTML = '<img alt="Vista previa"><div class="marker">📍</div>';
  area.appendChild(pv);
  const show = async () => {
    stampState.page = +sel.value;
    const canvas = await renderPageCanvas(bytes, stampState.page, 1.4);
    pv.querySelector('img').src = canvas.toDataURL('image/jpeg', 0.85);
    placeMarker();
  };
  const placeMarker = () => {
    const m = pv.querySelector('.marker');
    m.style.left = (stampState.x * 100) + '%';
    m.style.top = (stampState.y * 100) + '%';
  };
  sel.onchange = show;
  pv.addEventListener('click', (e) => {
    const r = pv.getBoundingClientRect();
    stampState.x = Math.min(0.98, Math.max(0.02, (e.clientX - r.left) / r.width));
    stampState.y = Math.min(0.98, Math.max(0.02, (e.clientY - r.top) / r.height));
    placeMarker();
  });
  await show();
}

// ---------- procesar ----------
async function processTool() {
  const btn = $('#btn-process');
  btn.disabled = true;
  clearStatus();
  setStatus('Procesando en tu equipo…');
  try {
    const id = currentTool.id;
    const f0 = currentFiles[0];
    const name0 = baseName(f0.name);
    let savedMsg = null, extra = '';
    const progress = (i, total) => setStatus('Procesando… página ' + i + ' de ' + total);

    if (id === 'unir') {
      if (currentFiles.length < 2) throw new Error('Elige al menos 2 PDF para unir.');
      const list = [];
      for (const f of currentFiles) list.push(await fileBytes(f));
      const out = await mergePdfs(list);
      savedMsg = await saveResult('unido.pdf', out, 'application/pdf');
      extra = currentFiles.length + ' PDF unidos · ' + fmtSize(out.length);
    } else if (id === 'separar') {
      const bytes = await fileBytes(f0);
      const doc = await loadPdf(bytes);
      const ranges = $('#opt-ranges').value.trim();
      if (!ranges) throw new Error('Escribe las páginas, por ejemplo: 1-3, 5');
      const idx = parseRanges(ranges, doc.getPageCount());
      const out = await extractPages(bytes, idx);
      savedMsg = await saveResult(name0 + '-paginas.pdf', out, 'application/pdf');
      extra = idx.length + ' páginas extraídas de ' + doc.getPageCount();
    } else if (id === 'comprimir') {
      const bytes = await fileBytes(f0);
      const out = radioState.compress === 'fuerte'
        ? await compressStrong(bytes, 0.62, 1.35, progress)
        : await compressLossless(bytes);
      savedMsg = await saveResult(name0 + '-comprimido.pdf', out, 'application/pdf');
      const pct = Math.round((1 - out.length / bytes.length) * 100);
      extra = fmtSize(bytes.length) + ' → ' + fmtSize(out.length) + (pct > 0 ? ' (' + pct + '% menos)' : ' (este PDF ya estaba optimizado)');
    } else if (id === 'organizar') {
      if (!thumbsState) throw new Error('Espera a que carguen las miniaturas.');
      const plan = thumbsState.filter((t) => !t.deleted);
      if (!plan.length) throw new Error('Borraste todas las páginas; restaura al menos una.');
      const out = await organizePdf(await fileBytes(f0), plan);
      savedMsg = await saveResult(name0 + '-organizado.pdf', out, 'application/pdf');
      extra = plan.length + ' páginas en el PDF final';
    } else if (id === 'img2pdf') {
      const list = [];
      for (const f of currentFiles) {
        list.push({ bytes: await fileBytes(f), type: /png/i.test(f.type) || /\.png$/i.test(f.name) ? 'png' : 'jpg' });
      }
      const out = await imagesToPdf(list);
      savedMsg = await saveResult('imagenes.pdf', out, 'application/pdf');
      extra = list.length + ' imágenes · ' + fmtSize(out.length);
    } else if (id === 'pdf2img') {
      const fmt = radioState.imgfmt || 'jpg';
      const imgs = await pdfToImages(await fileBytes(f0), fmt, 2, progress);
      if (imgs.length === 1) {
        savedMsg = await saveResult(name0 + '-' + imgs[0].name, imgs[0].bytes, 'image/' + (fmt === 'png' ? 'png' : 'jpeg'));
      } else {
        const zip = new JSZip();
        imgs.forEach((im) => zip.file(im.name, im.bytes));
        const zbytes = await zip.generateAsync({ type: 'uint8array' });
        savedMsg = await saveResult(name0 + '-imagenes.zip', zbytes, 'application/zip');
      }
      extra = imgs.length + ' imágenes creadas';
    } else if (id === 'texto') {
      const pages = await extractTextPages(await fileBytes(f0), progress);
      const text = pages.map((t, i) => '--- Página ' + (i + 1) + ' ---\n' + t).join('\n\n');
      if (!text.replace(/--- Página \d+ ---/g, '').trim()) {
        throw new Error('Este PDF no trae texto (parece escaneado). Prueba la herramienta OCR escaneados.');
      }
      savedMsg = await saveResult(name0 + '.txt', new TextEncoder().encode(text), 'text/plain');
      showResultText(text);
      extra = pages.length + ' páginas';
    } else if (id === 'proteger') {
      const pass = $('#opt-pass').value;
      if (!pass) throw new Error('Escribe la contraseña.');
      const bytes = await fileBytes(f0);
      if (radioState.protect === 'poner') {
        const out = await protectPdf(bytes, pass);
        savedMsg = await saveResult(name0 + '-protegido.pdf', out, 'application/pdf');
        extra = 'Ahora pide contraseña al abrirlo. Guárdala bien: sin ella no se puede abrir.';
      } else {
        let out;
        try { out = await unprotectPdf(bytes, pass); }
        catch (e) { throw new Error('No se pudo quitar: revisa que la contraseña sea la correcta.'); }
        savedMsg = await saveResult(name0 + '-sin-clave.pdf', out, 'application/pdf');
        extra = 'Contraseña quitada.';
      }
    } else if (id === 'firmar') {
      if (!stampState) throw new Error('Espera a que cargue la vista previa.');
      const canvas = $('#sig-pad');
      const ctx = canvas.getContext('2d');
      const data = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
      let hasInk = false;
      for (let i = 3; i < data.length; i += 4) if (data[i] > 0) { hasInk = true; break; }
      if (!hasInk) throw new Error('Primero dibuja tu firma en el recuadro blanco.');
      const blob = await new Promise((r) => canvas.toBlob(r, 'image/png'));
      const out = await stampImage(stampState.bytes, stampState.page - 1,
        new Uint8Array(await blob.arrayBuffer()), stampState.x, stampState.y);
      savedMsg = await saveResult(name0 + '-firmado.pdf', out, 'application/pdf');
      extra = 'Firma puesta en la página ' + stampState.page;
    } else if (id === 'escribir') {
      if (!stampState) throw new Error('Espera a que cargue la vista previa.');
      const text = $('#opt-text').value.trim();
      if (!text) throw new Error('Escribe el texto que quieres poner.');
      const out = await stampText(stampState.bytes, stampState.page - 1, text,
        stampState.x, stampState.y, +(radioState.textsize || 16));
      savedMsg = await saveResult(name0 + '-escrito.pdf', out, 'application/pdf');
      extra = 'Texto puesto en la página ' + stampState.page;
    } else if (id === 'ocr') {
      setStatus('Leyendo el escaneo en español… puede tardar.');
      const pages = await ocrPdf(await fileBytes(f0), (i, total, done) => {
        if (done) setStatus('OCR: página ' + i + ' de ' + total + ' lista…');
      });
      const text = cleanXmlText(pages.map((t, i) => '--- Página ' + (i + 1) + ' ---\n' + t).join('\n\n'));
      savedMsg = await saveResult(name0 + '-ocr.txt', new TextEncoder().encode(text), 'text/plain');
      showResultText(text);
      extra = pages.length + ' páginas leídas';
    } else if (id === 'pdf2word') {
      const out = await pdfToDocx(await fileBytes(f0), progress);
      if (!out || out.length < 4 || out[0] !== 0x50 || out[1] !== 0x4B)
        throw new Error('No se pudo crear el Word. Inténtalo de nuevo.');
      savedMsg = await saveResult(docxFileName(f0.name), out, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      extra = 'Word con formato aproximado: tamaños, negritas, colores, imágenes y tablas simples';
    } else if (id === 'office2pdf') {
      const lines = await officeToLines(f0);
      const out = await textToPdf(name0, lines);
      savedMsg = await saveResult(name0 + '.pdf', out, 'application/pdf');
      extra = 'PDF básico con el texto (sin diseño ni imágenes)';
    }

    if (savedMsg === null) setStatus('Guardado cancelado. Tu resultado no se guardó.', '');
    else setStatus('✅ ' + savedMsg + (extra ? '\n' + extra : ''), 'ok');
  } catch (e) {
    console.error(e);
    setStatus('⚠️ ' + (e && e.message ? e.message : 'Algo salió mal procesando el archivo.'), 'err');
  } finally {
    btn.disabled = false;
  }
}
function showResultText(text) {
  const r = $('#result');
  r.innerHTML = '<pre></pre>';
  r.querySelector('pre').textContent = text.slice(0, 6000);
  r.classList.remove('hidden');
}

async function officeToLines(file) {
  const bytes = await fileBytes(file);
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  if (ext === 'docx') {
    const res = await mammoth.extractRawText({ arrayBuffer: bytes.buffer });
    return res.value.split('\n').map(cleanXmlText);
  }
  if (ext === 'xlsx') {
    const wb = XLSX.read(bytes, { type: 'array' });
    const lines = [];
    for (const sheetName of wb.SheetNames) {
      lines.push('', '== Hoja: ' + sheetName + ' ==');
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: false, defval: '' });
      for (const row of rows) lines.push(row.join('   |   '));
    }
    return lines.map(cleanXmlText);
  }
  if (ext === 'pptx') {
    const zip = await JSZip.loadAsync(bytes);
    const slideNames = Object.keys(zip.files)
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
      .sort((a, b) => (+a.match(/(\d+)/)[1]) - (+b.match(/(\d+)/)[1]));
    const lines = [];
    for (let i = 0; i < slideNames.length; i++) {
      const xml = await zip.files[slideNames[i]].async('string');
      const texts = [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]);
      lines.push('', '== Diapositiva ' + (i + 1) + ' ==', ...texts);
    }
    return lines.map(cleanXmlText);
  }
  throw new Error('Formato no soportado. Usa .docx, .xlsx o .pptx.');
}

// ---------- actualizaciones ----------
function showModal(title, body, actions) {
  $('#modal-title').textContent = title;
  $('#modal-body').textContent = body;
  const box = $('#modal-actions');
  box.innerHTML = '';
  actions.forEach(([label, cls, fn]) => {
    const b = document.createElement('button');
    b.textContent = label; b.className = cls;
    b.onclick = () => { $('#modal').classList.add('hidden'); if (fn) fn(); };
    box.appendChild(b);
  });
  $('#modal').classList.remove('hidden');
}
function compareVersions(a, b) {
  const pa = String(a).replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b).replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    if ((pa[i] || 0) !== (pb[i] || 0)) return (pa[i] || 0) - (pb[i] || 0);
  }
  return 0;
}
async function checkUpdates() {
  const btn = $('#btn-updates');
  btn.disabled = true; btn.textContent = '⟳ Buscando actualización…';
  try {
    let info;
    if (isElectron) {
      info = await window.pdfApp.checkUpdate();
    } else {
      const res = await fetch('https://api.github.com/repos/' + REPO + '/releases/latest',
        { headers: { Accept: 'application/vnd.github+json' } });
      if (res.status === 404) throw new Error('Todavía no hay versiones publicadas.');
      if (!res.ok) throw new Error('GitHub respondió ' + res.status + '. Revisa tu internet.');
      const rel = await res.json();
      const apk = (rel.assets || []).find((a) => /\.apk$/i.test(a.name));
      info = {
        currentVersion: APP_VERSION,
        latestVersion: String(rel.tag_name || '').replace(/^v/, ''),
        hasUpdate: compareVersions(rel.tag_name, APP_VERSION) > 0,
        releaseName: rel.name || rel.tag_name,
        notes: rel.body || '',
        asset: apk ? { name: apk.name, url: apk.browser_download_url } : null
      };
    }
    if (!info.hasUpdate) {
      showModal('Ya tienes la última versión', 'PDF Local v' + APP_VERSION + ' está al día.', [['Listo', 'yes', null]]);
    } else {
      showModal('Actualización disponible',
        info.releaseName + '\n\n' + (info.notes || '').slice(0, 400) +
        '\n\n¿Quieres instalarla ahora?',
        [['Cancelar', 'no', null], ['Instalar', 'yes', async () => {
          try {
            if (isElectron) await window.pdfApp.installUpdate(info);
            else if (info.asset) window.open(info.asset.url, '_system');
            else showModal('Sin instalador', 'La versión nueva aún no trae instalador para este equipo.', [['Listo', 'yes', null]]);
          } catch (e) {
            showModal('No se pudo instalar', e.message || String(e), [['Listo', 'yes', null]]);
          }
        }]]);
    }
  } catch (e) {
    showModal('No se pudo buscar', (e.message || String(e)) + '\n\nLa app sigue funcionando sin internet; solo las actualizaciones lo necesitan.', [['Listo', 'yes', null]]);
  } finally {
    btn.disabled = false; btn.textContent = '⟳ ACTUALIZACIONES';
  }
}

// ---------- inicio ----------
function init() {
  buildMenu();
  const savedTheme = localStorage.getItem('pdflocal-theme');
  if (savedTheme === 'dark') document.body.classList.add('dark');
  $('#btn-theme').textContent = document.body.classList.contains('dark') ? '☀️' : '🌙';
  $('#btn-theme').onclick = () => {
    document.body.classList.toggle('dark');
    localStorage.setItem('pdflocal-theme', document.body.classList.contains('dark') ? 'dark' : 'light');
    $('#btn-theme').textContent = document.body.classList.contains('dark') ? '☀️' : '🌙';
  };
  $('#btn-back').onclick = closeTool;
  $('#btn-updates').onclick = checkUpdates;
  $('#btn-process').onclick = processTool;
  const platform = isElectron ? 'Windows' : (isCapacitor ? 'Android' : 'Web');
  $('#version-label').textContent = platform + ' v' + APP_VERSION;

  const dz = $('#dropzone');
  const input = $('#file-input');
  dz.onclick = () => input.click();
  input.onchange = () => { addFiles([...input.files]); input.value = ''; };
  ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('drag'); }));
  ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('drag'); }));
  dz.addEventListener('drop', (e) => addFiles([...e.dataTransfer.files]));
  document.addEventListener('dragover', (e) => e.preventDefault());
  document.addEventListener('drop', (e) => e.preventDefault());
}
function addFiles(files) {
  if (!files.length || !currentTool) return;
  if (currentTool.multiple) currentFiles = currentFiles.concat(files);
  else currentFiles = [files[0]];
  renderFileList();
  onFilesChanged();
}
document.addEventListener('DOMContentLoaded', init);

// Para pruebas automatizadas
window.PDFLocalTools = {
  mergePdfs, parseRanges, extractPages, organizePdf, compressLossless, compressStrong,
  imagesToPdf, protectPdf, unprotectPdf, isEncrypted, stampImage, stampText,
  textToPdf, textPagesToDocx, pdfToDocx, extractFormattedPages, formattedPagesToDocx, extractTextPages, pdfToImages, ocrPdf, officeToLines,
  loadPdf, APP_VERSION, cleanXmlText, xmlEsc, docxFileName
};
