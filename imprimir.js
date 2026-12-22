/* =====================================================================
   Vista de impresión fiel al Excel — Combustible CES
   Lee el .xlsx que genera la app (SCP-FOR-008 y SCP-FOR-013) y lo dibuja
   por páginas con los mismos anchos, altos, celdas combinadas, bordes,
   rellenos, letras, formatos de número, logo y encabezado/pie del original.
   Las fórmulas sin resultado guardado se calculan igual que Excel.
   ===================================================================== */
(function (W) {
  'use strict';
  var PX_PT = 96 / 72, EMU = 9525;
  var NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  function xml(s) { return new DOMParser().parseFromString(s, 'application/xml'); }
  function kids(el, name) { var o = []; if (!el) return o; for (var n = el.firstElementChild; n; n = n.nextElementSibling) if (n.localName === name) o.push(n); return o; }
  function kid(el, name) { return kids(el, name)[0] || null; }
  function all(el, name) { return el ? Array.prototype.slice.call(el.getElementsByTagNameNS('*', name)) : []; }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function colNum(c) { var n = 0; for (var i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; }
  function parseRef(r) { var m = /^\$?([A-Z]+)\$?(\d+)$/.exec(r); return m ? { c: colNum(m[1]), r: +m[2] } : null; }
  function parseRange(s) { var p = s.replace(/\$/g, '').split(':'); var a = parseRef(p[0]), b = parseRef(p[1] || p[0]); return { c1: a.c, r1: a.r, c2: b.c, r2: b.r }; }

  /* ---------- colores (tema, índice, ARGB y matiz) ---------- */
  var IDX = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
  function tint(hex, t) {
    if (!t) return hex;
    var r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
    var mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2, h = 0, s = 0, d = mx - mn;
    if (d) { s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
    l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
    function f(p, q, x) { if (x < 0) x += 1; if (x > 1) x -= 1; return x < 1 / 6 ? p + (q - p) * 6 * x : x < .5 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p; }
    var q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
    var o = s ? [f(p, q, h + 1 / 3), f(p, q, h), f(p, q, h - 1 / 3)] : [l, l, l];
    return o.map(function (v) { return ('0' + Math.round(v * 255).toString(16)).slice(-2); }).join('').toUpperCase();
  }
  function color(el, theme, def) {
    if (!el) return def;
    var hex = null;
    if (el.getAttribute('rgb')) hex = el.getAttribute('rgb').slice(-6);
    else if (el.getAttribute('theme') !== null) hex = theme[+el.getAttribute('theme')] || null;
    else if (el.getAttribute('indexed') !== null) { var i = +el.getAttribute('indexed'); hex = i === 64 ? null : IDX[i] || null; }
    if (!hex) return def;
    return '#' + tint(hex, parseFloat(el.getAttribute('tint') || 0));
  }

  /* ---------- formatos de número ---------- */
  function fmtNum(v, code, id) {
    if (typeof v !== 'number' || !isFinite(v)) return { t: v === null || v === undefined ? '' : String(v) };
    code = code || '';
    if (id === 14 || (/[dmy]/i.test(code.replace(/"[^"]*"/g, '')) && !/0/.test(code))) {
      var d = new Date(Math.round((v - 25569) * 864e5));
      return { t: ('0' + d.getUTCDate()).slice(-2) + '/' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '/' + d.getUTCFullYear() };
    }
    if (!code || id === 0 || code === 'General') {
      if (Number.isInteger(v)) return { t: String(v) };
      return { t: String(Number(v.toPrecision(10))) };
    }
    var secs = code.split(';'), sec = v < 0 && secs[1] ? secs[1] : v === 0 && secs[2] ? secs[2] : secs[0];
    var acct = /\*/.test(sec), money = /"\$"|\$/.test(sec);
    if (v === 0 && /"-"/.test(sec)) return { t: '-', pre: money ? '$' : '', acct: acct };
    var m = /0(?:\.(0+))?/.exec(sec.replace(/"[^"]*"/g, '')), dec = m && m[1] ? m[1].length : 0;
    var miles = /#,##/.test(sec), pct = /%/.test(sec);
    var n = Math.abs(pct ? v * 100 : v), txt = miles ? n.toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec }) : n.toFixed(dec);
    var neg = v < 0 && !secs[1] ? '-' : (v < 0 && /\\-|-/.test(sec.replace(/"[^"]*"/g, '')) ? '-' : '');
    return { t: neg + txt + (pct ? '%' : ''), pre: money ? '$' : '', acct: acct };
  }

  /* ---------- fórmulas (las que usan las plantillas: + - * / & ^, SUM, IFERROR, comparaciones) ---------- */
  function XErr(m) { this.m = m; }
  function evalFormula(f, get) {
    var toks = [], i = 0, s = f;
    while (i < s.length) {
      var ch = s[i], m;
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '"') { var j = i + 1, str = ''; while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { str += '"'; j += 2; continue; } break; } str += s[j++]; } toks.push({ k: 's', v: str }); i = j + 1; continue; }
      if ((m = /^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?/.exec(s.slice(i)))) { toks.push({ k: m[1] ? 'rg' : 'ref', v: m[0] }); i += m[0].length; continue; }
      if ((m = /^[A-Z][A-Z0-9.]*(?=\()/.exec(s.slice(i)))) { toks.push({ k: 'fn', v: m[0] }); i += m[0].length; continue; }
      if ((m = /^\d+(\.\d+)?(E[+-]?\d+)?/i.exec(s.slice(i)))) { toks.push({ k: 'n', v: parseFloat(m[0]) }); i += m[0].length; continue; }
      if ((m = /^(<=|>=|<>|[-+*/^&(),=<>%])/.exec(s.slice(i)))) { toks.push({ k: 'op', v: m[0] }); i += m[0].length; continue; }
      throw new XErr('token');
    }
    var p = 0;
    function peek(v) { return toks[p] && toks[p].k === 'op' && toks[p].v === v; }
    function num(x) { if (x instanceof XErr) throw x; if (Array.isArray(x)) x = x[0]; if (x === '' || x === null || x === undefined) return 0; if (typeof x === 'number') return x; var n = parseFloat(x); if (isNaN(n)) throw new XErr('#VALUE!'); return n; }
    function cmp() { var a = cat(); while (toks[p] && toks[p].k === 'op' && /^(=|<>|<|>|<=|>=)$/.test(toks[p].v)) { var o = toks[p++].v, b = cat(); a = o === '=' ? a == b : o === '<>' ? a != b : o === '<' ? num(a) < num(b) : o === '>' ? num(a) > num(b) : o === '<=' ? num(a) <= num(b) : num(a) >= num(b); } return a; }
    function cat() { var a = add(); while (peek('&')) { p++; a = String(a === null ? '' : a) + String(add()); } return a; }
    function add() { var a = mul(); while (peek('+') || peek('-')) { var o = toks[p++].v, b = mul(); a = o === '+' ? num(a) + num(b) : num(a) - num(b); } return a; }
    function mul() { var a = pow(); while (peek('*') || peek('/')) { var o = toks[p++].v, b = pow(); if (o === '/') { if (num(b) === 0) throw new XErr('#DIV/0!'); a = num(a) / num(b); } else a = num(a) * num(b); } return a; }
    function pow() { var a = un(); while (peek('^')) { p++; a = Math.pow(num(a), num(un())); } return a; }
    function un() { if (peek('-')) { p++; return -num(un()); } if (peek('+')) { p++; return un(); } return prim(); }
    function prim() {
      var t = toks[p++]; if (!t) throw new XErr('fin');
      if (t.k === 'n' || t.k === 's') return t.v;
      if (t.k === 'ref') return get(t.v.replace(/\$/g, ''));
      if (t.k === 'rg') { var R = parseRange(t.v), o = []; for (var r = R.r1; r <= R.r2; r++) for (var c = R.c1; c <= R.c2; c++) o.push({ c: c, r: r }); return o.map(function (x) { return get(x); }); }
      if (t.k === 'op' && t.v === '(') { var v = cmp(); p++; return v; }
      if (t.k === 'fn') {
        p++; var args = [], name = t.v.toUpperCase();
        if (!peek(')')) { for (;;) { var st = p; try { args.push({ v: cmp() }); } catch (e) { if (!(e instanceof XErr)) throw e; args.push({ e: e }); var d = 0; while (toks[p] && !(d === 0 && toks[p].k === 'op' && (toks[p].v === ',' || toks[p].v === ')'))) { if (toks[p].k === 'op' && toks[p].v === '(') d++; if (toks[p].k === 'op' && toks[p].v === ')') d--; p++; } } if (peek(',')) { p++; continue; } break; } }
        p++;
        function val(a) { if (a.e) throw a.e; return a.v; }
        if (name === 'SUM') return args.reduce(function (s, a) { var v = val(a); (Array.isArray(v) ? v : [v]).forEach(function (x) { if (x instanceof XErr) throw x; if (typeof x === 'number') s += x; else if (!Array.isArray(v) && x !== '' && x !== null) s += num(x); }); return s; }, 0);
        if (name === 'IFERROR') return args[0].e || (typeof args[0].v === 'number' && !isFinite(args[0].v)) ? val(args[1]) : args[0].v;
        if (name === 'ROUND') return Math.round(num(val(args[0])) * Math.pow(10, num(val(args[1])))) / Math.pow(10, num(val(args[1])));
        if (name === 'ABS') return Math.abs(num(val(args[0])));
        if (name === 'IF') return val(args[0]) ? val(args[1]) : args[2] ? val(args[2]) : false;
        throw new XErr('fn ' + name);
      }
      throw new XErr('sintaxis');
    }
    var v = cmp(); if (p < toks.length) throw new XErr('sobra');
    return v;
  }

  /* ---------- lectura del libro ---------- */
  function leer(bytes, hoja) {
    return JSZip.loadAsync(bytes).then(function (z) {
      function txt(p) { var f = z.file(p); return f ? f.async('string') : Promise.resolve(null); }
      return Promise.all([txt('xl/workbook.xml'), txt('xl/_rels/workbook.xml.rels'), txt('xl/styles.xml'), txt('xl/sharedStrings.xml'), txt('xl/theme/theme1.xml')]).then(function (a) {
        var wb = xml(a[0]), rels = xml(a[1]), st = xml(a[2]), ss = a[3] ? xml(a[3]) : null, th = a[4] ? xml(a[4]) : null;
        var hojas = all(wb, 'sheet'), idx = -1, rid = null;
        hojas.forEach(function (s, i) { if (idx < 0 && s.getAttribute('name').trim() === String(hoja).trim()) { idx = i; rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'); } });
        if (idx < 0) throw new Error('No se encontró la hoja "' + hoja + '"');
        var target = null; all(rels, 'Relationship').forEach(function (r) { if (r.getAttribute('Id') === rid) target = r.getAttribute('Target'); });
        var path = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
        var dn = {}; all(wb, 'definedName').forEach(function (d) { if (+d.getAttribute('localSheetId') === idx) dn[d.getAttribute('name')] = d.textContent; });
        return Promise.all([txt(path), txt(path.replace(/worksheets\/(sheet\d+\.xml)$/, 'worksheets/_rels/$1.rels'))]).then(function (b) {
          return modelo(z, xml(b[0]), b[1] ? xml(b[1]) : null, path, st, ss, th, dn);
        });
      });
    });
  }

  function modelo(z, sh, shRels, path, st, ss, th, dn) {
    /* tema */
    var theme = [];
    if (th) { var cs = all(th, 'clrScheme')[0]; if (cs) { var map = {}; for (var n = cs.firstElementChild; n; n = n.nextElementSibling) { var c = n.firstElementChild; map[n.localName] = c ? (c.getAttribute('lastClr') || c.getAttribute('val')) : null; } theme = [map.lt1, map.dk1, map.lt2, map.dk2, map.accent1, map.accent2, map.accent3, map.accent4, map.accent5, map.accent6, map.hlink, map.folHlink]; } }
    /* estilos */
    var numFmts = {}; all(st, 'numFmt').forEach(function (n) { numFmts[+n.getAttribute('numFmtId')] = n.getAttribute('formatCode'); });
    var fonts = kids(kid(st.documentElement, 'fonts'), 'font').map(function (f) {
      function v(nm) { var e = kid(f, nm); return e ? (e.getAttribute('val') === null ? true : e.getAttribute('val')) : null; }
      var b = v('b'), i = v('i'), u = v('u');
      return { b: b && b !== '0' && b !== 'false', i: i && i !== '0' && i !== 'false', u: !!u && u !== 'none', sz: parseFloat(v('sz') || 11), name: v('name') || 'Calibri', color: color(kid(f, 'color'), theme, '#000000') };
    });
    var fills = kids(kid(st.documentElement, 'fills'), 'fill').map(function (f) { var pf = kid(f, 'patternFill'); if (!pf || pf.getAttribute('patternType') !== 'solid') return null; return color(kid(pf, 'fgColor'), theme, null); });
    var borders = kids(kid(st.documentElement, 'borders'), 'border').map(function (b) {
      var o = {}; ['left', 'right', 'top', 'bottom'].forEach(function (s) { var e = kid(b, s); if (e && e.getAttribute('style')) o[s] = { s: e.getAttribute('style'), c: color(kid(e, 'color'), theme, '#000000') }; }); return o;
    });
    var xfs = kids(kid(st.documentElement, 'cellXfs'), 'xf').map(function (x) {
      var al = kid(x, 'alignment') || { getAttribute: function () { return null; } };
      return { nf: +(x.getAttribute('numFmtId') || 0), font: +(x.getAttribute('fontId') || 0), fill: +(x.getAttribute('fillId') || 0), border: +(x.getAttribute('borderId') || 0),
        h: al.getAttribute('horizontal'), v: al.getAttribute('vertical') || 'bottom', wrap: al.getAttribute('wrapText') === '1' || al.getAttribute('wrapText') === 'true', ind: +(al.getAttribute('indent') || 0) };
    });
    /* textos compartidos */
    function runs(si) {
      var rr = kids(si, 'r'); if (!rr.length) return all(si, 't').map(function (t) { return t.textContent; }).join('');
      return { runs: rr.map(function (r) { var pr = kid(r, 'rPr'), t = kid(r, 't'), o = { t: t ? t.textContent : '' };
        if (pr) { var sz = kid(pr, 'sz'), b = kid(pr, 'b'), i = kid(pr, 'i'), c = kid(pr, 'color');
          if (sz) o.sz = parseFloat(sz.getAttribute('val')); if (b) o.b = b.getAttribute('val') !== '0'; if (i) o.i = i.getAttribute('val') !== '0'; if (c) o.color = color(c, theme, null); }
        return o; }) };
    }
    var strs = ss ? all(ss, 'si').map(runs) : [];
    /* columnas y filas */
    var colsW = {}, baseW = 8.43, sfp = all(sh, 'sheetFormatPr')[0];
    if (sfp && sfp.getAttribute('defaultColWidth')) baseW = parseFloat(sfp.getAttribute('defaultColWidth'));
    else if (sfp && sfp.getAttribute('baseColWidth')) baseW = parseFloat(sfp.getAttribute('baseColWidth')) + 5 / 7;
    var defH = sfp && sfp.getAttribute('defaultRowHeight') ? parseFloat(sfp.getAttribute('defaultRowHeight')) : 15;
    var hidC = {};
    all(sh, 'col').forEach(function (c) { for (var i = +c.getAttribute('min'); i <= +c.getAttribute('max'); i++) { colsW[i] = parseFloat(c.getAttribute('width')); if (c.getAttribute('hidden') === '1') hidC[i] = true; } });
    function cw(c) { return hidC[c] ? 0 : Math.round((colsW[c] !== undefined ? colsW[c] : baseW) * 7); }
    var rowsH = {}, hidR = {}, cells = {}, maxR = 0, maxC = 0;
    all(sh, 'row').forEach(function (r) {
      var rn = +r.getAttribute('r'); maxR = Math.max(maxR, rn);
      if (r.getAttribute('ht')) rowsH[rn] = parseFloat(r.getAttribute('ht'));
      if (r.getAttribute('hidden') === '1') hidR[rn] = true;
      kids(r, 'c').forEach(function (c) {
        var ref = parseRef(c.getAttribute('r')); maxC = Math.max(maxC, ref.c);
        var t = c.getAttribute('t'), ve = kid(c, 'v'), fe = kid(c, 'f'), ie = kid(c, 'is'), v = null;
        if (t === 's' && ve) v = strs[+ve.textContent];
        else if (t === 'inlineStr' && ie) v = runs(ie);
        else if (t === 'str' || t === 'e') v = ve ? ve.textContent : null;
        else if (t === 'b') v = ve ? ve.textContent === '1' : null;
        else if (ve) v = parseFloat(ve.textContent);
        cells[ref.r + ':' + ref.c] = { v: v, f: fe ? fe.textContent : null, fv: !!ve, s: +(c.getAttribute('s') || 0) };
      });
    });
    function rh(r) { return hidR[r] ? 0 : (rowsH[r] !== undefined ? rowsH[r] : defH) * PX_PT; }
    /* fórmulas sin resultado guardado */
    var calc = {}, enCurso = {};
    function valor(x) {
      var key = typeof x === 'string' ? (x.indexOf(':') > 0 ? x : (function () { var p = parseRef(x); return p.r + ':' + p.c; })()) : x.r + ':' + x.c;
      var c = cells[key]; if (!c) return null;
      if (!c.f || c.fv) return c.v;
      if (key in calc) return calc[key];
      if (enCurso[key]) throw new XErr('circular');
      enCurso[key] = true;
      try { calc[key] = evalFormula(c.f, valor); if (calc[key] === null || calc[key] === undefined) calc[key] = 0; } catch (e) { calc[key] = e instanceof XErr ? e : new XErr('?'); }
      delete enCurso[key]; return calc[key];
    }
    /* formato condicional: reglas "contiene texto" (p. ej. el tipo de combustible en verde) */
    var dxfs = kids(kid(st.documentElement, 'dxfs'), 'dxf').map(function (d) {
      var f = kid(d, 'font'), fl = kid(d, 'fill'), pf = fl ? kid(fl, 'patternFill') : null, o = {};
      if (f) { var c = kid(f, 'color'); if (c) o.color = color(c, theme, null); if (kid(f, 'b')) o.b = true; }
      if (pf) { o.fill = color(kid(pf, 'bgColor'), theme, null) || color(kid(pf, 'fgColor'), theme, null); }
      return o;
    });
    var reglas = [];
    all(sh, 'conditionalFormatting').forEach(function (cf) {
      var rangos = (cf.getAttribute('sqref') || '').split(' ').filter(Boolean).map(parseRange);
      kids(cf, 'cfRule').forEach(function (r) {
        var tipo = r.getAttribute('type'); if (tipo !== 'containsText' && tipo !== 'beginsWith' && tipo !== 'endsWith') return;
        reglas.push({ rangos: rangos, tipo: tipo, texto: (r.getAttribute('text') || '').toLowerCase(), pri: +(r.getAttribute('priority') || 999), dxf: dxfs[+r.getAttribute('dxfId')] || {} });
      });
    });
    reglas.sort(function (a, b) { return a.pri - b.pri; });
    function condicional(r, c, texto) {
      if (!texto) return null; var t = String(texto).toLowerCase();
      for (var i = 0; i < reglas.length; i++) { var g = reglas[i];
        if (!g.rangos.some(function (R) { return r >= R.r1 && r <= R.r2 && c >= R.c1 && c <= R.c2; })) continue;
        if (g.tipo === 'containsText' ? t.indexOf(g.texto) >= 0 : g.tipo === 'beginsWith' ? t.indexOf(g.texto) === 0 : t.slice(-g.texto.length) === g.texto) return g.dxf; }
      return null;
    }
    /* combinadas */
    var merges = all(sh, 'mergeCell').map(function (m) { return parseRange(m.getAttribute('ref')); });
    /* área de impresión, títulos y saltos */
    var area = null, titulos = null;
    if (dn['_xlnm.Print_Area']) { var pa = dn['_xlnm.Print_Area'].split('!').pop(); area = parseRange(pa); }
    if (dn['_xlnm.Print_Titles']) { var mt = /\$?(\d+):\$?(\d+)/.exec(dn['_xlnm.Print_Titles'].split('!').pop()); if (mt) titulos = { r1: +mt[1], r2: +mt[2] }; }
    var dim = all(sh, 'dimension')[0];
    if (!area) { area = dim ? parseRange(dim.getAttribute('ref')) : { c1: 1, r1: 1, c2: maxC, r2: maxR }; }
    var saltos = all(kid(sh.documentElement, 'rowBreaks'), 'brk').map(function (b) { return +b.getAttribute('id'); });
    var ps = all(sh, 'pageSetup')[0], pm = all(sh, 'pageMargins')[0], po = all(sh, 'printOptions')[0], hf = all(sh, 'headerFooter')[0];
    function at(e, n, d) { return e && e.getAttribute(n) !== null ? parseFloat(e.getAttribute(n)) : d; }
    var pagina = { orient: ps && ps.getAttribute('orientation') || 'portrait', mL: at(pm, 'left', .7), mR: at(pm, 'right', .7), mT: at(pm, 'top', .75), mB: at(pm, 'bottom', .75), hdr: at(pm, 'header', .3), ftr: at(pm, 'footer', .3),
      centH: po && po.getAttribute('horizontalCentered') === '1', centV: po && po.getAttribute('verticalCentered') === '1' };
    var hfTxt = function (n) { var e = hf ? kid(hf, n) : null; return e ? e.textContent : ''; };
    var encab = partesHF(hfTxt('oddHeader')), pie = partesHF(hfTxt('oddFooter'));
    /* imágenes ancladas a celdas */
    var imgs = Promise.resolve([]);
    var dr = all(sh, 'drawing')[0];
    if (dr && shRels) {
      var drId = dr.getAttribute('r:id') || dr.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'), drT = null;
      all(shRels, 'Relationship').forEach(function (r) { if (r.getAttribute('Id') === drId) drT = r.getAttribute('Target'); });
      if (drT) {
        var drPath = resolver(path, drT);
        imgs = Promise.all([z.file(drPath) && z.file(drPath).async('string'), z.file(drPath.replace(/drawings\/(drawing\d+\.xml)$/, 'drawings/_rels/$1.rels')) ? z.file(drPath.replace(/drawings\/(drawing\d+\.xml)$/, 'drawings/_rels/$1.rels')).async('string') : null]).then(function (d) {
          if (!d[0]) return [];
          var dx = xml(d[0]), drr = d[1] ? xml(d[1]) : null, rmap = {};
          if (drr) all(drr, 'Relationship').forEach(function (r) { rmap[r.getAttribute('Id')] = resolver(drPath, r.getAttribute('Target')); });
          var anch = all(dx, 'twoCellAnchor').concat(all(dx, 'oneCellAnchor'));
          return Promise.all(anch.map(function (a) {
            var blip = all(a, 'blip')[0]; if (!blip) return null;
            var emb = blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'), mp = rmap[emb];
            if (!mp || !z.file(mp)) return null;
            function pt(e) { return e ? { c: +kid(e, 'col').textContent + 1, co: +kid(e, 'colOff').textContent / EMU, r: +kid(e, 'row').textContent + 1, ro: +kid(e, 'rowOff').textContent / EMU } : null; }
            var from = pt(kid(a, 'from')), to = pt(kid(a, 'to')), ext = all(a, 'ext').filter(function (e) { return e.getAttribute('cx'); })[0];
            return z.file(mp).async('base64').then(function (b64) { return { src: 'data:image/' + (/\.jpe?g$/i.test(mp) ? 'jpeg' : 'png') + ';base64,' + b64, from: from, to: to, cx: ext ? +ext.getAttribute('cx') / EMU : 0, cy: ext ? +ext.getAttribute('cy') / EMU : 0 }; });
          })).then(function (l) { return l.filter(Boolean); });
        });
      }
    }
    return imgs.then(function (im) {
      return { condicional: condicional, cells: cells, xfs: xfs, fonts: fonts, fills: fills, borders: borders, numFmts: numFmts, merges: merges, area: area, titulos: titulos, saltos: saltos, pagina: pagina, encab: encab, pie: pie, imgs: im, cw: cw, rh: rh, valor: valor, hidR: hidR };
    });
  }
  function resolver(base, t) { if (t.charAt(0) === '/') return t.slice(1); var p = base.split('/'); p.pop(); t.split('/').forEach(function (s) { if (s === '..') p.pop(); else if (s !== '.') p.push(s); }); return p.join('/'); }
  function partesHF(s) {
    var o = { L: '', C: '', R: '' }, cur = 'C';
    s = (s || '').replace(/&"[^"]*"/g, '').replace(/&\d+/g, '').replace(/&[BIUSXY]/g, '');
    var re = /&([LCR])/g, last = 0, m;
    while ((m = re.exec(s))) { o[cur] += s.slice(last, m.index); cur = m[1]; last = re.lastIndex; }
    o[cur] += s.slice(last);
    return o;
  }

  /* ---------- dibujo ---------- */
  function familia(n) {
    if (/nexa/i.test(n)) return '"' + n + '","Nexa","Lexend","Source Sans 3",sans-serif';
    if (/calibri/i.test(n)) return '"Calibri","Carlito","Source Sans 3",sans-serif';
    return '"' + n + '","Source Sans 3",sans-serif';
  }
  function borde(b) {
    if (!b) return 'none';
    var w = { thin: '1px solid', medium: '2px solid', thick: '3px solid', hair: '1px dotted', dotted: '1px dotted', dashed: '1px dashed', mediumDashed: '2px dashed', dashDot: '1px dashed', mediumDashDot: '2px dashed', dashDotDot: '1px dotted', mediumDashDotDot: '2px dotted', slantDashDot: '2px dashed', double: '3px double' }[b.s] || '1px solid';
    return w + ' ' + b.c;
  }
  function claseCss(M) {
    return M.xfs.map(function (x, i) {
      var f = M.fonts[x.font] || M.fonts[0], fill = M.fills[x.fill];
      var css = 'font-family:' + familia(f.name) + ';font-size:' + (f.sz * PX_PT).toFixed(2) + 'px;color:' + f.color + ';font-weight:' + (f.b || /black/i.test(f.name) ? 700 : 400) + (f.i ? ';font-style:italic' : '') + (f.u ? ';text-decoration:underline' : '') +
        ';vertical-align:' + ({ top: 'top', center: 'middle', bottom: 'bottom', justify: 'middle', distributed: 'middle' }[x.v] || 'bottom') +
        (fill ? ';background:' + fill : '') + (x.wrap ? ';white-space:pre-wrap;overflow-wrap:anywhere' : ';white-space:pre') +
        (x.ind ? ';padding-left:' + (3 + x.ind * 9) + 'px' : '');
      if (x.h) css += ';text-align:' + ({ center: 'center', centerContinuous: 'center', left: 'left', right: 'right', justify: 'justify', distributed: 'center', fill: 'left' }[x.h] || 'left');
      return '.x' + i + '{' + css + '}';
    }).join('\n');
  }
  function textoCelda(M, c) {
    var x = M.xfs[c.s] || M.xfs[0], v = c.f && !c.fv ? M.valor(c.r + ':' + c.c) : c.v;
    if (v instanceof XErr) return { html: '', alin: '' };
    if (v === null || v === undefined || v === '') return { html: '', alin: '' };
    if (typeof v === 'boolean') return { html: v ? 'VERDADERO' : 'FALSO', alin: 'center' };
    if (typeof v === 'number') {
      var o = fmtNum(v, M.numFmts[x.nf], x.nf);
      if (o.acct) return { html: '<span class="ac"><span>' + esc(o.pre || '') + '</span><span>' + esc(o.t) + '</span></span>', alin: 'right', acct: true };
      return { html: esc((o.pre || '') + o.t), alin: 'right' };
    }
    if (v && v.runs) {
      var f0 = M.fonts[x.font] || M.fonts[0];
      return { html: v.runs.map(function (r) { var st = '';
        if (r.sz && r.sz !== f0.sz) st += 'font-size:' + (r.sz * PX_PT).toFixed(2) + 'px;';
        if (r.b !== undefined && r.b !== f0.b) st += 'font-weight:' + (r.b ? 700 : 400) + ';';
        if (r.i) st += 'font-style:italic;'; if (r.color && r.color !== f0.color) st += 'color:' + r.color + ';';
        var tx = esc(r.t.replace(/\t/g, '  ')); return st ? '<span style="' + st + '">' + tx + '</span>' : tx; }).join(''), alin: 'left', plano: v.runs.map(function (r) { return r.t; }).join('') };
    }
    var s = String(v).replace(/\t/g, '  ');
    return { html: esc(s), alin: 'left', plano: s };
  }

  /* celdas cubiertas por combinadas, ajustadas a las filas de cada página */
  function tabla(M, filas, cols) {
    var ini = {}, cub = {}, vis = {}; filas.forEach(function (r) { vis[r] = true; });
    M.merges.forEach(function (m) {
      var rs = []; for (var r = m.r1; r <= m.r2; r++) if (vis[r] && M.rh(r) > 0) rs.push(r);
      if (!rs.length) return;
      var cs = []; for (var c = m.c1; c <= m.c2; c++) if (cols.indexOf(c) >= 0 && M.cw(c) > 0) cs.push(c);
      if (!cs.length) return;
      ini[rs[0] + ':' + cs[0]] = { rs: rs.length, cs: cs.length, m: m };
      rs.forEach(function (r) { cs.forEach(function (c) { if (r !== rs[0] || c !== cs[0]) cub[r + ':' + c] = true; }); });
    });
    var h = '<table class="xt"><colgroup>' + cols.map(function (c) { return '<col style="width:' + M.cw(c) + 'px">'; }).join('') + '</colgroup><tbody>';
    filas.forEach(function (r) {
      var alto = M.rh(r); if (alto <= 0) return;
      h += '<tr style="height:' + alto.toFixed(2) + 'px">';
      cols.forEach(function (c) {
        if (M.cw(c) <= 0) return;
        var k = r + ':' + c; if (cub[k]) return;
        var mg = ini[k], cel = M.cells[k] || { s: 0, v: null }; cel.r = r; cel.c = c;
        var x = M.xfs[cel.s] || M.xfs[0];
        /* bordes: los de la celda y, en combinadas, los de las celdas del contorno */
        function bd(rr, cc, lado) { var e = M.cells[rr + ':' + cc]; var xx = e ? M.xfs[e.s] : (rowS(rr) || colS(cc)); return xx ? M.borders[xx.border] && M.borders[xx.border][lado] : null; }
        function rowS() { return null; } function colS() { return null; }
        var r2 = mg ? mg.m.r2 : r, c2 = mg ? mg.m.c2 : c;
        var bT = bd(r, c, 'top'), bL = bd(r, c, 'left'), bR = bd(r, c2, 'right'), bB = bd(r2, c, 'bottom');
        /* Excel también dibuja la línea si la define la celda vecina (p. ej. el borde izquierdo de la columna siguiente) */
        if (!bR) bR = bd(r, c2 + 1, 'left'); if (!bB) bB = bd(r2 + 1, c, 'top'); if (!bT) bT = bd(r - 1, c, 'bottom'); if (!bL) bL = bd(r, c - 1, 'right');
        var t = textoCelda(M, cel);
        var cd = M.condicional(r, c, t.plano !== undefined ? t.plano : '');
        var st = (cd && cd.fill ? 'background:' + cd.fill + ';' : '') + (cd && cd.color ? 'color:' + cd.color + ';' : '') + (cd && cd.b ? 'font-weight:700;' : '') + 'border-top:' + borde(bT) + ';border-left:' + borde(bL) + ';border-right:' + borde(bR) + ';border-bottom:' + borde(bB) + (x.h ? '' : ';text-align:' + (t.alin || 'left'));
        h += '<td class="x' + cel.s + '"' + (mg ? (mg.rs > 1 ? ' rowspan="' + mg.rs + '"' : '') + (mg.cs > 1 ? ' colspan="' + mg.cs + '"' : '') : '') + ' style="' + st + '">' + (t.html ? '<div class="cv' + (t.acct ? ' acw' : '') + '">' + t.html + '</div>' : '') + '</td>';
      });
      h += '</tr>';
    });
    return h + '</tbody></table>';
  }
  function imagenes(M, filas, cols) {
    var y = {}, acc = 0; filas.forEach(function (r) { y[r] = acc; acc += M.rh(r); });
    var x = {}, ax = 0; cols.forEach(function (c) { x[c] = ax; ax += M.cw(c); });
    return M.imgs.filter(function (im) { return y[im.from.r] !== undefined && x[im.from.c] !== undefined; }).map(function (im) {
      var left = x[im.from.c] + im.from.co, top = y[im.from.r] + im.from.ro, w = im.cx, hh = im.cy;
      if (im.to && x[im.to.c] !== undefined && y[im.to.r] !== undefined) { w = x[im.to.c] + im.to.co - left; hh = y[im.to.r] + im.to.ro - top; }
      return '<img class="xi" src="' + im.src + '" style="left:' + (left + 2).toFixed(1) + 'px;top:' + (top + 2).toFixed(1) + 'px;width:' + w.toFixed(1) + 'px;height:' + hh.toFixed(1) + 'px" alt="">';
    }).join('');
  }

  /* ---------- páginas ---------- */
  var CARTA = { w: 11, h: 8.5 };
  function paginar(M, o) {
    o = o || {};
    var A = M.area; if (o.hastaCol) A = { c1: A.c1, r1: A.r1, c2: colNum(o.hastaCol), r2: A.r2 };
    var cols = []; for (var c = A.c1; c <= A.c2; c++) if (M.cw(c) > 0) cols.push(c);
    var ancho = cols.reduce(function (s, c) { return s + M.cw(c); }, 0);
    var P = M.pagina, pw = (CARTA.w - P.mL - P.mR) * 96, ph = (CARTA.h - P.mT - P.mB) * 96;
    var esc = Math.min(o.maxEscala || 1, pw / (ancho + 4)), altoUtil = ph / esc - 4;
    var filas = []; for (var r = A.r1; r <= A.r2; r++) if (M.rh(r) > 0) filas.push(r);
    /* ajustarHoja: si todo el formato cabe en una sola hoja reduciendo la escala hasta cierto límite, va en una sola hoja (sin páginas casi vacías) */
    if (o.ajustarHoja) { var tot = filas.reduce(function (s, r) { return s + M.rh(r); }, 0) + 4; if (tot > altoUtil) { var e1 = ph / tot; if (e1 >= esc * (o.minRel || 0.6)) { esc = e1; altoUtil = ph / esc - 4; o = Object.assign({}, o, { ignorarSaltos: true }); } } }
    var T = M.titulos, titulo = T ? filas.filter(function (r) { return r >= T.r1 && r <= T.r2; }) : [];
    var altoT = titulo.reduce(function (s, r) { return s + M.rh(r); }, 0);
    if (!o.ignorarSaltos && M.saltos.length) {
      var tramos = [], a = 0, ini = true;
      filas.forEach(function (r) { a += M.rh(r); if (M.saltos.indexOf(r) >= 0) { tramos.push(a); a = titulo.length ? altoT : 0; } });
      tramos.push(a);
      var mayor = Math.max.apply(null, tramos) + 4;
      if (mayor > altoUtil && mayor <= altoUtil * 1.12) { esc = ph / mayor; altoUtil = ph / esc - 4; }
    }
    /* filas que no se separan (combinadas verticales y bloques pedidos) */
    function grupo(r) { var g = r; M.merges.forEach(function (m) { if (m.r1 < m.r2 && r > m.r1 && r <= m.r2) g = Math.min(g, m.r1); }); return g; }
    var saltos = o.ignorarSaltos ? [] : M.saltos, paginas = [], act = [], alto = 0;
    function cerrar() { if (act.length) paginas.push(act); act = []; alto = 0; }
    filas.forEach(function (r, i) {
      var esT = titulo.indexOf(r) >= 0;
      if (esT && paginas.length === 0) { act.push(r); alto += M.rh(r); return; }
      if (esT) return;
      var h = M.rh(r), lim = altoUtil - (paginas.length && titulo.length ? altoT : 0);
      if (alto + h > lim + 0.5 && act.some(function (x) { return titulo.indexOf(x) < 0; })) {
        /* no partir una combinada: mover el inicio del grupo a la página nueva */
        var g = grupo(r), mover = [];
        if (g < r) { while (act.length && act[act.length - 1] >= g) mover.unshift(act.pop()); }
        cerrar(); if (titulo.length) { act = titulo.slice(); alto = altoT; }
        mover.forEach(function (x) { act.push(x); alto += M.rh(x); });
      }
      act.push(r); alto += h;
      if (saltos.indexOf(r) >= 0 && i < filas.length - 1) { cerrar(); if (titulo.length) { act = titulo.slice(); alto = altoT; } }
    });
    cerrar();
    /* reparto final: si el corte entre las dos últimas hojas no es un salto del formato original,
       se pasan filas de la penúltima a la última (sin partir combinadas) para que el bloque final
       (totales, firmas, notas) no quede solo ni la penúltima casi vacía */
    var altoDe = function (pg) { return pg.reduce(function (s2, r) { return s2 + M.rh(r); }, 0); };
    var datos = function (pg) { return pg.filter(function (r) { return titulo.indexOf(r) < 0; }); };
    for (var gi = 0; gi < 400 && paginas.length > 1; gi++) {
      var PA = paginas[paginas.length - 2], PB = paginas[paginas.length - 1], dA = datos(PA);
      if (!dA.length) { paginas.splice(paginas.length - 2, 1); continue; }
      var ult = dA[dA.length - 1]; if (saltos.indexOf(ult) >= 0) break;
      var g0 = grupo(ult), mov = dA.filter(function (r) { return r >= g0; }), hm = altoDe(mov);
      if (altoDe(PB) + hm > altoUtil + 0.5) break;
      var vacia = mov.length === dA.length;
      if (!vacia && altoDe(datos(PA)) - hm < altoDe(datos(PB)) + hm) break;
      var tB = PB.filter(function (r) { return titulo.indexOf(r) >= 0; });
      paginas[paginas.length - 1] = tB.concat(mov.concat(datos(PB)).sort(function (x, y) { return x - y; }));
      if (vacia) { if (paginas.length === 2 && titulo.length && tB.length === 0) paginas[1] = titulo.slice().concat(paginas[1]); paginas.splice(paginas.length - 2, 1); }
      else paginas[paginas.length - 2] = PA.filter(function (r) { return mov.indexOf(r) < 0; });
    }
    return { paginas: paginas.filter(function (p) { return p.some(function (r) { return titulo.indexOf(r) < 0; }) || paginas.length === 1; }), cols: cols, ancho: ancho, escala: esc, pw: pw, ph: ph };
  }

  function documento(libros, titulo) {
    /* libros: [{M, pag, nombre}] → HTML completo de impresión (carta horizontal) */
    var css = '', pags = [], total = 0;
    libros.forEach(function (L) { total += L.pag.paginas.length; });
    var n = 0;
    libros.forEach(function (L, li) {
      var M = L.M, G = L.pag, P = M.pagina;
      css += claseCss(M).replace(/\.x(\d+)\{/g, '.l' + li + ' .x$1{') + '\n';
      G.paginas.forEach(function (filas) {
        n++;
        var alto = filas.reduce(function (s, r) { return s + M.rh(r); }, 0) + 4, w = (G.ancho + 4) * G.escala, h = alto * G.escala;
        var offX = P.centH ? (G.pw - w) / 2 : 0, offY = P.centV ? Math.max(0, (G.ph - h) / 2) : 0;
        function hf(o, cls) { return '<div class="' + cls + '">' + ['L', 'C', 'R'].map(function (k) { return '<span>' + esc((o[k] || '').replace(/&P/g, n).replace(/&N/g, total).replace(/&A/g, L.nombre || '').trim()) + '</span>'; }).join('') + '</div>'; }
        pags.push('<section class="hoja l' + li + '" style="padding:' + (P.mT * 96).toFixed(1) + 'px ' + (P.mR * 96).toFixed(1) + 'px ' + (P.mB * 96).toFixed(1) + 'px ' + (P.mL * 96).toFixed(1) + 'px">' +
          hf(M.encab, 'enc" style="top:' + (P.hdr * 96).toFixed(1) + 'px;left:' + (P.mL * 96).toFixed(1) + 'px;right:' + (P.mR * 96).toFixed(1) + 'px') +
          '<div class="marco" style="width:' + w.toFixed(1) + 'px;height:' + h.toFixed(1) + 'px;margin:' + offY.toFixed(1) + 'px 0 0 ' + offX.toFixed(1) + 'px"><div class="lienzo" style="padding:2px;width:' + (G.ancho + 4) + 'px;height:' + alto.toFixed(1) + 'px;transform:scale(' + G.escala.toFixed(5) + ')">' +
          tabla(M, filas, G.cols) + imagenes(M, filas, G.cols) + '</div></div>' +
          hf(M.pie, 'pie" style="bottom:' + (P.ftr * 96).toFixed(1) + 'px;left:' + (P.mL * 96).toFixed(1) + 'px;right:' + (P.mR * 96).toFixed(1) + 'px') +
          '<div class="npag">Página ' + n + ' de ' + total + '</div></section>');
      });
    });
    var base = location.href.replace(/[^/]*$/, '');
    return '<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>' + esc(titulo) + '</title><style>' +
      '@font-face{font-family:"Lexend";font-weight:400 600;src:url(' + base + 'fonts/lexend-latin-600-normal.woff2) format("woff2")}@font-face{font-family:"Lexend";font-weight:700 900;src:url(' + base + 'fonts/lexend-latin-700-normal.woff2) format("woff2")}' +
      '@font-face{font-family:"Source Sans 3";font-weight:400 500;src:url(' + base + 'fonts/source-sans-3-latin-400-normal.woff2) format("woff2")}@font-face{font-family:"Source Sans 3";font-weight:600 900;src:url(' + base + 'fonts/source-sans-3-latin-700-normal.woff2) format("woff2")}' +
      '@page{size:letter landscape;margin:0}*{box-sizing:border-box}html,body{margin:0;padding:0}' +
      '.hoja{position:relative;width:11in;height:8.5in;overflow:hidden;background:#fff;page-break-after:always;break-after:page}.hoja:last-child{page-break-after:auto;break-after:auto}' +
      '.marco{position:relative;overflow:visible}.lienzo{position:relative;transform-origin:0 0}' +
      '.xt{border-collapse:collapse;table-layout:fixed;width:100%}.xt td{padding:1px 4px;overflow:hidden;line-height:1.15}.xt td .cv{max-height:100%}.ac{display:flex;justify-content:space-between;gap:6px}.acw{width:100%}' +
      '.xi{position:absolute;pointer-events:none}' +
      '.enc,.pie{position:absolute;display:grid;grid-template-columns:1fr 1fr 1fr;font:11px "Lexend","Source Sans 3",sans-serif;color:#333}.enc span:nth-child(2),.pie span:nth-child(2){text-align:center}.enc span:nth-child(3),.pie span:nth-child(3){text-align:right}' +
      '.npag{position:absolute;bottom:' + '0.12in;left:0;right:0;text-align:center;font:9px "Source Sans 3",sans-serif;color:#888}' +
      '@media print and (orientation:portrait){.hoja{zoom:.7727;margin:0 auto}}' +
      '@media screen{html{background:#5c6670}body{padding:18px 0;display:flex;flex-direction:column;align-items:center;gap:18px;zoom:var(--z,1)}.hoja{box-shadow:0 6px 24px rgba(0,0,0,.35)}}' +
      css + '</style></head><body>' + pags.join('') + '</body></html>';
  }

  function preparar(trabajos, titulo) {
    /* trabajos: [{bytes, hoja, nombre, opciones}] */
    return Promise.all(trabajos.map(function (t) {
      return leer(t.bytes, t.hoja).then(function (M) { return { M: M, pag: paginar(M, t.opciones), nombre: t.nombre }; });
    })).then(function (libros) {
      return { html: documento(libros, titulo), paginas: libros.reduce(function (s, l) { return s + l.pag.paginas.length; }, 0), libros: libros };
    });
  }

  W.IMPRIMIR = { preparar: preparar, leer: leer, paginar: paginar, evalFormula: evalFormula, fmtNum: fmtNum };
})(window);
