/* =====================================================================
   Lector de tickets de combustible (CCF / DTE) — Combustible CES
   1) QR del ticket: código de generación y fecha exactos (cada proveedor
      usa su propio enlace: Ricoh/ACTIPETROL, FERRUSAL, GrupoRVQ, Hacienda…).
   2) OCR (Tesseract.js, gratis, en el teléfono): total, galones, precio,
      FOVIAL+COTRANS, sello de recepción, estación y combustible.
   3) Verificación cruzada: galones × precio = total y
      FOVIAL ($0.20/gal) + COTRANS ($0.10/gal) = 0.30 × galones.
   ===================================================================== */
(function (W) {
  'use strict';
  var UUID = /[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}/i;

  /* ---------- QR ---------- */
  function parseQR(text) {
    var t = String(text || '').trim(), out = { url: /^https?:\/\//i.test(t) ? t : null };
    try {
      var u = new URL(t);
      u.searchParams.forEach(function (v, k) {
        if (!out.codigo && UUID.test(v)) out.codigo = UUID.exec(v)[0];
        if (!out.fecha && /fech|fec/i.test(k) && /^\d{4}-\d{2}-\d{2}/.test(v)) out.fecha = v.slice(0, 10);
      });
    } catch (e) { /* no es URL */ }
    if (!out.codigo && UUID.test(t)) out.codigo = UUID.exec(t)[0];
    if (!out.fecha) { var f = /(20\d{2})-(\d{2})-(\d{2})/.exec(t); if (f) out.fecha = f[0]; }
    if (out.codigo) out.codigo = out.codigo.toUpperCase();
    return out;
  }

  /* ---------- utilidades OCR ---------- */
  function money(s) {
    if (s == null) return null;
    s = String(s).replace(/\s/g, '').replace(/[Oo]/g, '0').replace(/,/g, '.');
    if (/^\d+\.\d{2}$/.test(s)) return Number(s);
    if (/^\d{3,5}$/.test(s)) return Number(s) / 100;           // "$405" -> 4.05 (punto perdido)
    var m = /(\d+)\.?(\d{2})$/.exec(s); return m ? Number(m[1] + '.' + m[2]) : null;
  }
  function hexFix(s) {
    return String(s).toUpperCase().replace(/[£€]/g, 'E').replace(/[OQ]/g, '0').replace(/[IL|!]/g, '1').replace(/S/g, '5').replace(/G/g, '6').replace(/Z/g, '2').replace(/T/g, '7').replace(/[^0-9A-F-]/g, '');
  }
  function mode(arr) { var c = {}, best = null; arr.forEach(function (v) { var k = v.toFixed(2); c[k] = (c[k] || 0) + 1; if (best === null || c[k] > c[best] || (c[k] === c[best] && Number(k) > Number(best))) best = k; }); return best === null ? null : Number(best); }
  function close(a, b, tol) { return a != null && b != null && Math.abs(a - b) <= tol; }
  function norm(s) { return String(s || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/TEXCACO|T0XACO|TOXACO|TEXAC0/g, 'TEXACO').replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }

  /* ---------- análisis del texto ---------- */
  function parseOCR(text, ctx) {
    ctx = ctx || {};
    var raw = String(text || ''), T = raw.replace(/\r/g, ''), L = T.split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
    var r = { campos: {}, avisos: [] };

    // total: valor más repetido entre líneas de total / forma de pago
    var tots = [];
    L.forEach(function (l) {
      if (/sub\s*total|exent|gravad/i.test(l)) return;
      var m = /(?:^|\b)(?:tota[l1t]|pos\s*texaco|efectivo|electivo|tex|monto)\s*[:.]?\s*\$?\s*([0-9oO]{1,4}[.,]?\s?[0-9oO]{2})\b/i.exec(l);
      if (m) { var v = money(m[1]); if (v && v > 1 && v < 5000) tots.push(v); }
    });
    var total = mode(tots);

    // precio por galón: "@ 4.860", "€9 5 110", "@5.110"
    var precio = null;
    L.forEach(function (l) {
      if (precio) return;
      var m = /(?:@|€|©)\d?\s*\$?\s*([3-7])\s*[.,]?\s*(\d{3})\b/.exec(l) || (/(?:di[eé]s|regul|super|especial)/i.test(l) && /(?:^|[^\d.,])([3-7])[.,\s](\d{3})(?![\d])/.exec(l.replace(/\[\d\]/g, '')));
      if (m) precio = Number(m[1] + '.' + (m[2] + '0').slice(0, 3));
    });

    // FOVIAL + COTRANS
    var fc = null;
    L.forEach(function (l) { var m = /fovial\s*\+?\s*cotrans\s*:?\s*\$?\s*([0-9oO]{1,3}[.,]?\s?[0-9oO]{2})/i.exec(l); if (m && fc === null) fc = money(m[1]); });

    // galones leídos: "13.785 G", "13 504 Q", "Galones: 12.3", "Cantidad 10.000"
    var galOCR = null;
    L.forEach(function (l) {
      if (galOCR !== null) return;
      var m = /\b(\d{1,3})\s*[.,\s]\s*(\d{3,5})\s*(?:G|GL|GAL|GALONES|Q|6|a)\b/i.exec(l) || /^\W{0,3}(\d{1,3})[.,](\d{3,5})\W{0,2}\s*[A-Za-z]?\s*$/.exec(l) || /gal(?:ones)?\s*[:=]?\s*(\d{1,3})[.,](\d{2,5})/i.exec(l) || /cantidad\s*[:=]?\s*(\d{1,3})[.,](\d{2,5})/i.exec(l);
      if (m) { var g = Number(m[1] + '.' + m[2]); if (g > 0.5 && g < 400) galOCR = g; }
    });

    // galones: el valor que cuadra con total/precio y con FOVIAL+COTRANS
    var gTP = total && precio ? total / precio : null, gFC = fc ? fc / 0.30 : null, gal = null, gEstado = 'falta', gNota = '';
    var okTP = galOCR !== null && gTP !== null && close(galOCR, gTP, Math.max(0.01, gTP * 0.003));
    var okFC = galOCR !== null && gFC !== null && close(galOCR, gFC, 0.05);
    var tpFC = gTP !== null && gFC !== null && close(gTP, gFC, 0.06);
    if (okTP) { gal = galOCR; gEstado = 'ok'; gNota = 'Galones × precio = total' + (okFC ? ' y cuadra con FOVIAL + COTRANS' : ''); }
    else if (okFC) { gal = galOCR; gEstado = 'ok'; gNota = 'Cuadra con FOVIAL + COTRANS ($0.30 por galón)'; precio = null; }
    else if (tpFC) { gal = Math.round(gTP * 1000) / 1000; gEstado = 'calc'; gNota = 'Calculado: total ÷ precio, confirmado con FOVIAL + COTRANS. Verifica el tercer decimal en el ticket.'; }
    else if (gTP !== null && galOCR === null && gFC === null) { gal = Math.round(gTP * 1000) / 1000; gEstado = 'calc1'; gNota = 'Calculado: total ÷ precio. Verifica en el ticket.'; }
    else if (galOCR !== null) { gal = galOCR; gEstado = 'revisar'; gNota = 'Los valores del ticket no cuadran entre sí; revisa los galones.'; }
    else if (gTP !== null) { gal = Math.round(gTP * 1000) / 1000; gEstado = 'revisar'; gNota = 'Calculado con total ÷ precio, sin confirmar. Revisa en el ticket.'; }
    if (gal !== null) r.campos.galones = { v: gal, estado: gEstado, nota: gNota };
    if (gal !== null && total !== null && (!precio || !close(gal * precio, total, 0.05))) precio = Math.round(total / gal * 1000) / 1000;
    if (total !== null) r.campos.monto = { v: total, estado: gal !== null && precio && close(gal * precio, total, 0.05) ? 'ok' : (tots.length > 1 ? 'ok' : 'revisar'), nota: tots.length > 1 ? 'Coincide en ' + tots.filter(function (x) { return x.toFixed(2) === total.toFixed(2); }).length + ' líneas del ticket' : '' };
    if (precio) r.campos.precio = { v: precio, estado: 'info' };
    if (fc !== null) r.campos.fovial_cotrans = { v: fc, estado: 'info' };

    // código de generación (si no vino del QR)
    var cod = null, m1;
    for (var i = 0; i < L.length && !cod; i++) {
      var cand = hexFix(L[i].replace(/\s/g, ''));
      m1 = UUID.exec(cand); if (m1) cod = m1[0];
      if (!cod && /cod\.?\s*gen|generaci/i.test(L[i]) && L[i + 1]) { m1 = UUID.exec(hexFix(L[i + 1].replace(/\s/g, ''))); if (m1) cod = m1[0]; }
    }
    if (cod) r.campos.codigo_generacion = { v: cod.toUpperCase(), estado: 'revisar', nota: 'Leído por OCR: compáralo con el ticket' };

    // sello de recepción: año + 36 caracteres
    var sello = null;
    for (i = 0; i < L.length && !sello; i++) {
      var l = L[i];
      if (/recepci|sello/i.test(l)) {
        var s = (l.replace(/^.*?(recepci[oó]n|sello)\s*:?/i, '') + (L[i + 1] && !/fecha|datos|nombre/i.test(L[i + 1]) ? L[i + 1] : '')).replace(/[^0-9A-Za-z£€]/g, '').toUpperCase().replace(/[£€]/g, 'E');
        var m2 = /20[2-3]\d[0-9A-Z]{26,36}/.exec(s); if (m2) sello = m2[0];
      }
    }
    if (sello) r.campos.sello_recepcion = { v: sello, estado: 'revisar', nota: 'Leído por OCR: compáralo con el ticket' };

    // fecha
    var fm = /\b([0-3]?\d)\s*[\/.-]\s*([01]?\d)\s*[\/.-]\s*(202[5-9]|203\d)/.exec(T);
    if (fm) { var d = Number(fm[1]), mo = Number(fm[2]); if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) r.campos.fecha = { v: fm[3] + '-' + String(mo).padStart(2, '0') + '-' + String(d).padStart(2, '0'), estado: 'revisar' }; }

    // combustible
    var cb = /\bdi[eé]s[eo]l\b/i.test(T) ? 'DIESEL' : /\bsuper\b|especial/i.test(T) ? 'SUPER' : /\bregular\b/i.test(T) ? 'REGULAR' : null;
    if (cb) r.campos.combustible = { v: cb, estado: 'ok' };

    // estación: busca primero el nombre del catálogo; luego el propietario; luego una línea con TEXACO/PUMA/UNO/SHELL
    var NT = norm(T), est = null, ests = ctx.estaciones || [];
    ests.slice().sort(function (a, b) { return b.nombre.length - a.nombre.length; }).some(function (e) { if (NT.indexOf(norm(e.nombre)) >= 0) { est = { v: e.nombre, estado: 'ok', nota: 'Estación del catálogo' }; return true; } return false; });
    if (!est) {
      var head = ' ' + norm(L.slice(0, 14).join(' ')) + ' ', cands = ests.filter(function (e) { var k = norm(e.nombre).replace(/^(TEXACO|PUMA|UNO|SHELL|ALBA)\s+/, ''); return k.length >= 4 && head.indexOf(' ' + k + ' ') >= 0; });
      if (cands.length) { cands.sort(function (a, b) { return b.nombre.length - a.nombre.length; }); est = { v: cands[0].nombre, estado: cands.length === 1 ? 'ok' : 'revisar', nota: 'Estación del catálogo' }; }
    }
    if (!est) {
      var hits = ests.filter(function (e) { return e.propietario && NT.indexOf(norm(e.propietario).slice(0, 18)) >= 0; });
      var hl = L.slice(0, 8).map(norm).find(function (x) { return /^(TEXACO|PUMA|UNO|SHELL|ALBA)\b/.test(x) && x.length <= 30; });
      if (hl) est = { v: hl, estado: 'revisar', nota: hits.length ? 'Propietario: ' + hits[0].propietario : 'Estación nueva: confirma el nombre' };
      else if (hits.length === 1) est = { v: hits[0].nombre, estado: 'revisar', nota: 'Por el propietario ' + hits[0].propietario };
    }
    if (est) r.campos.estacion = est;

    if (gal === null) r.avisos.push('No se pudieron leer los galones. Escríbelos del ticket.' + (gFC ? ' Aproximado según FOVIAL + COTRANS: ' + gFC.toFixed(2) + ' gal.' : ''));
    if (total === null) r.avisos.push('No se pudo leer el total. Escríbelo del ticket.');
    return r;
  }

  /* ---------- preprocesado de la foto para OCR (escala de grises + umbral adaptativo) ---------- */
  function preprocess(img, maxW, modo) {
    maxW = maxW || 1600;
    var k = Math.min(2.2, maxW / img.width), w = Math.round(img.width * k), h = Math.round(img.height * k);
    var c = document.createElement('canvas'); c.width = w; c.height = h;
    var x = c.getContext('2d', { willReadFrequently: true }); x.imageSmoothingQuality = 'high'; x.drawImage(img, 0, 0, w, h);
    var d = x.getImageData(0, 0, w, h), p = d.data, g = new Float32Array(w * h), I = new Float64Array((w + 1) * (h + 1));
    for (var i = 0, j = 0; i < p.length; i += 4, j++) g[j] = 0.299 * p[i] + 0.587 * p[i + 1] + 0.114 * p[i + 2];
    if (modo === 'gris') {
      var lo = 255, hi = 0; for (j = 0; j < g.length; j += 7) { if (g[j] < lo) lo = g[j]; if (g[j] > hi) hi = g[j]; }
      var sc = 255 / Math.max(40, hi - lo); for (i = 0, j = 0; i < p.length; i += 4, j++) { var q = Math.max(0, Math.min(255, (g[j] - lo) * sc)); p[i] = p[i + 1] = p[i + 2] = q; p[i + 3] = 255; }
      x.putImageData(d, 0, 0); return c;
    }
    for (var yy = 0; yy < h; yy++) { var s = 0; for (var xx = 0; xx < w; xx++) { s += g[yy * w + xx]; I[(yy + 1) * (w + 1) + xx + 1] = I[yy * (w + 1) + xx + 1] + s; } }
    var R = Math.max(12, Math.round(w / 40)), C = 12;
    for (yy = 0; yy < h; yy++) for (xx = 0; xx < w; xx++) {
      var x0 = Math.max(0, xx - R), y0 = Math.max(0, yy - R), x1 = Math.min(w, xx + R + 1), y1 = Math.min(h, yy + R + 1);
      var area = (x1 - x0) * (y1 - y0), sum = I[y1 * (w + 1) + x1] - I[y0 * (w + 1) + x1] - I[y1 * (w + 1) + x0] + I[y0 * (w + 1) + x0];
      var v = g[yy * w + xx] < sum / area - C ? 0 : 255, o = (yy * w + xx) * 4; p[o] = p[o + 1] = p[o + 2] = v; p[o + 3] = 255;
    }
    x.putImageData(d, 0, 0);
    return c;
  }

  /* ---------- motor OCR (Tesseract.js, se descarga una vez y queda en caché) ---------- */
  var worker = null;
  function loadTesseract() {
    if (W.Tesseract) return Promise.resolve();
    return new Promise(function (res, rej) { var s = document.createElement('script'); s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js'; s.onload = res; s.onerror = function () { rej(new Error('No se pudo descargar el lector de texto (requiere internet la primera vez).')); }; document.head.appendChild(s); });
  }
  function ocr(canvas, onProgress) {
    return loadTesseract().then(function () {
      W.__ocrProg = onProgress; if (!worker) worker = W.Tesseract.createWorker('spa', 1, { logger: function (m) { if (W.__ocrProg && m.status === 'recognizing text') W.__ocrProg(m.progress); } });
      return worker;
    }).then(function (wk) { return wk.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' }).then(function () { return wk.recognize(canvas); }); })
      .then(function (r) { return r.data.text; });
  }

  /* lectura completa: 1ª pasada binarizada; si faltan galones o total, 2ª pasada en grises y se combinan */
  function leer(img, ctx, onProgress) {
    var t1 = '';
    return ocr(preprocess(img, 1600), function (p) { onProgress && onProgress(p * 0.5); }).then(function (a) {
      t1 = a; var r = parseOCR(a, ctx);
      if (r.campos.galones && r.campos.galones.estado === 'ok' && r.campos.monto) return { r: r, text: a, pasadas: 1 };
      return ocr(preprocess(img, 1600, 'gris'), function (p) { onProgress && onProgress(0.5 + p * 0.5); }).then(function (b) {
        var rank = { ok: 3, calc: 2, calc1: 1, revisar: 0 };
        var opts = [parseOCR(a, ctx), parseOCR(b, ctx), parseOCR(a + '\n' + b, ctx)];
        opts.sort(function (x, y) { var gx = x.campos.galones ? rank[x.campos.galones.estado] : -1, gy = y.campos.galones ? rank[y.campos.galones.estado] : -1; return gy - gx; });
        var best = opts[0], all = parseOCR(a + '\n' + b, ctx);
        Object.keys(all.campos).forEach(function (k) { if (!best.campos[k]) best.campos[k] = all.campos[k]; });
        return { r: best, text: a + '\n-----\n' + b, pasadas: 2 };
      });
    });
  }

  /* precarga silenciosa del lector mientras la persona llena los primeros pasos */
  function precalentar() {
    var c = navigator.connection || {};
    if (worker || !navigator.onLine || c.saveData || /(^|-)2g$/.test(c.effectiveType || '')) return;
    loadTesseract().then(function () { if (!worker) worker = W.Tesseract.createWorker('spa', 1, { logger: function (m) { if (W.__ocrProg && m.status === 'recognizing text') W.__ocrProg(m.progress); } }); }).catch(function () {});
  }
  W.TICKET = { parseQR: parseQR, parseOCR: parseOCR, preprocess: preprocess, ocr: ocr, leer: leer, precalentar: precalentar };
  if (typeof module !== 'undefined' && module.exports) module.exports = W.TICKET;
})(typeof window !== 'undefined' ? window : globalThis);
