/* =====================================================================
   XGen — llenado fiel de las plantillas Excel de combustible (CES)
   Edita directamente el XML de las plantillas originales: conserva
   estilos, logos, celdas combinadas, formatos condicionales, validaciones,
   área de impresión y fórmulas. Solo escribe valores en las celdas.
   Requiere JSZip (navegador: window.JSZip · Node: require('jszip')).
   ===================================================================== */
(function (root) {
  'use strict';
  var JSZipLib = root.JSZip || (typeof require === 'function' ? require('jszip') : null);

  /* ---------- utilidades XML ---------- */
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function serial(iso) { var p = String(iso).slice(0, 10).split('-').map(Number); return (Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000; }
  function colNum(c) { var n = 0; for (var i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; }
  function blank(v) { return v === null || v === undefined || v === ''; }
  function cStr(ref, s, v) { return blank(v) ? '<c r="' + ref + '" s="' + s + '"/>' : '<c r="' + ref + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>'; }
  function cNum(ref, s, v) { return blank(v) || isNaN(Number(v)) ? '<c r="' + ref + '" s="' + s + '"/>' : '<c r="' + ref + '" s="' + s + '"><v>' + Number(v) + '</v></c>'; }
  function cF(ref, s, f, t) { return '<c r="' + ref + '" s="' + s + '"' + (t ? ' t="' + t + '"' : '') + '><f>' + esc(f) + '</f></c>'; }
  function cArr(ref, s, f) { return '<c r="' + ref + '" s="' + s + '" t="str" cm="1"><f t="array" ref="' + ref + '">' + esc(f) + '</f></c>'; }

  /* Divide una hoja en: cabecera (hasta <sheetData>), filas y cola */
  function splitSheet(xml) {
    var a = xml.indexOf('<sheetData>'), b = xml.indexOf('</sheetData>');
    var body = xml.slice(a + 11, b), rows = {}, order = [];
    var re = /<row [^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, m;
    while ((m = re.exec(body))) { var r = +/ r="(\d+)"/.exec(m[0])[1]; rows[r] = m[0]; order.push(r); }
    return { head: xml.slice(0, a), rows: rows, order: order, tail: xml.slice(b + 12) };
  }
  /* Estilos (s) por columna de una fila de plantilla */
  function rowStyles(rowXml) {
    var st = {}, re = /<c r="([A-Z]+)\d+"(?: s="(\d+)")?/g, m;
    while ((m = re.exec(rowXml))) st[m[1]] = m[2] || '0';
    return st;
  }
  function rowOpen(rowXml, r) { return /^<row [^>]*?>/.exec(rowXml)[0].replace(/\/>$/, '>').replace(/ r="\d+"/, ' r="' + r + '"'); }
  /* Mueve una fila completa (atributo r y referencias de celdas) */
  function moveRow(rowXml, from, to) {
    return rowXml.replace(/^(<row\b[^>]*? r=")\d+"/, '$1' + to + '"').replace(/(<c r="[A-Z]+)(\d+)"/g, function (_, a, n) { return a + (+n - from + to) + '"'; });
  }
  /* Reemplaza el contenido de una celda existente conservando su estilo */
  function setCell(rowXml, col, maker) {
    var re = new RegExp('<c r="(' + col + '\\d+)"(?: s="(\\d+)")?[^>]*?(?:/>|>[\\s\\S]*?</c>)');
    var m = re.exec(rowXml); if (!m) return rowXml;
    return rowXml.replace(m[0], maker(m[1], m[2] || '0'));
  }
  function shiftRange(ref, d, minRow) {
    return ref.replace(/(\$?[A-Z]+\$?)(\d+)/g, function (_, c, n) { n = +n; return c + (n >= minRow ? n + d : n); });
  }
  function rmCalcChain(zip, ct, wbRels) {
    zip.remove('xl/calcChain.xml');
    ct = ct.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
    wbRels = wbRels.replace(/<Relationship [^>]*Target="calcChain\.xml"\/>/, '');
    return { ct: ct, wbRels: wbRels };
  }
  function fullCalc(wb) { return wb.replace(/<calcPr ([^>]*?)\/>/, function (m, a) { return '<calcPr ' + a.replace(/ fullCalcOnLoad="\d"/, '') + ' fullCalcOnLoad="1"/>'; }); }
  function stripProps(app) { return app.replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/, '').replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, ''); }
  function load(bytes) { return JSZipLib.loadAsync(bytes); }
  function out(zip) {
    var type = (typeof Uint8Array !== 'undefined' && root.document) ? 'uint8array' : 'nodebuffer';
    return zip.generateAsync({ type: type, compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  function sheetPathByName(wbXml, relsXml, name) {
    var m = new RegExp('<sheet name="' + esc(name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*r:id="(rId\\d+)"').exec(wbXml);
    if (!m) return null;
    var t = new RegExp('<Relationship Id="' + m[1] + '"[^>]*Target="([^"]+)"').exec(relsXml) || new RegExp('<Relationship [^>]*Target="([^"]+)"[^>]*Id="' + m[1] + '"').exec(relsXml);
    return 'xl/' + t[1].replace(/^\/?xl\//, '');
  }

  /* =================================================================
     SCP-FOR-013 — Control de créditos fiscales (una hoja por ciclo)
     ciclos: [{hoja, saldoInicial, encargado, proyecto, tarjeta,
               filas:[{nRecarga, fechaRecarga, montoRecarga, fechaUso, estacion,
                       codigo, sello, galones, valor, placa}]}]
     Agrega las hojas al libro acumulado (después de la última hoja).
     ================================================================= */

  /* Algunas celdas de fecha de la plantilla tienen formato "General" (p. ej. SCP-FOR-013, columna B, filas 18, 19 y 24).
     Cuando se escribe una fecha en una de ellas se usa una copia de su mismo estilo (bordes, relleno, fuente) con formato de fecha. */
  function dateStyler(styles) {
    var m = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(styles);
    if (!m) return { fix: function (s) { return s; }, fix3: function (s) { return s; }, xml: function () { return styles; }, changed: false };
    var xfs = m[2].match(/<xf\b[^>]*?\/>|<xf\b[^>]*?>[\s\S]*?<\/xf>/g) || [], custom = {}, memo = {}, memo3 = {}, memoF = {}, id3 = null, nuevo3 = false, changed = false;
    styles.replace(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g, function (_, id, code) { custom[id] = code; });
    function isDate(id) {
      id = +id; if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true;
      var c = custom[id]; if (!c) return false;
      c = c.replace(/&quot;[^&]*&quot;/g, '').replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
      return /[dy]/i.test(c) || /m{1,4}.*[dy]|[dy].*m{1,4}/i.test(c);
    }
    return {
      fix: function (sId) {
        var i = +(sId || 0), xf = xfs[i]; if (!xf) return sId;
        var nf = (/ numFmtId="(\d+)"/.exec(xf) || [0, 0])[1];
        if (isDate(nf)) return sId;
        if (memo[i] !== undefined) return memo[i];
        var c = xf.replace(/^<xf\b/, '<xf').replace(/ numFmtId="\d+"/, '').replace(/ applyNumberFormat="\d"/, '').replace(/^<xf/, '<xf numFmtId="14" applyNumberFormat="1"');
        xfs.push(c); memo[i] = xfs.length - 1; changed = true; return memo[i];
      },
      /* galones con 3 decimales (nota 4 de la SCP-FOR-008): copia del mismo estilo con formato 0.000 */
      fix3: function (sId) {
        var i = +(sId || 0), xf = xfs[i]; if (!xf) return sId;
        var nf = (/ numFmtId="(\d+)"/.exec(xf) || [0, 0])[1];
        if (custom[nf] === '0.000') return sId;
        if (memo3[i] !== undefined) return memo3[i];
        if (id3 === null) { id3 = Object.keys(custom).find(function (k) { return custom[k] === '0.000'; }) || null;
          if (id3 === null) { id3 = String(Math.max.apply(null, [163].concat(Object.keys(custom).map(Number))) + 1); custom[id3] = '0.000'; nuevo3 = true; } }
        var c = xf.replace(/ numFmtId="\d+"/, '').replace(/ applyNumberFormat="\d"/, '').replace(/^<xf/, '<xf numFmtId="' + id3 + '" applyNumberFormat="1"');
        xfs.push(c); memo3[i] = xfs.length - 1; changed = true; return memo3[i];
      },
      /* fuente de un estilo, y copia del estilo con otra fuente (para uniformar celdas pegadas con otra letra) */
      fontOf: function (sId) { var xf = xfs[+(sId || 0)]; return xf ? (/ fontId="(\d+)"/.exec(xf) || [0, '0'])[1] : '0'; },
      withFont: function (sId, fontId) {
        var i = +(sId || 0), key = i + ':' + fontId, xf = xfs[i]; if (!xf) return sId;
        if (memoF[key] !== undefined) return memoF[key];
        var c = / fontId="\d+"/.test(xf) ? xf.replace(/ fontId="\d+"/, ' fontId="' + fontId + '"') : xf.replace(/^<xf/, '<xf fontId="' + fontId + '"');
        if (!/ applyFont="1"/.test(c)) c = c.replace(/^<xf/, '<xf applyFont="1"');
        xfs.push(c); memoF[key] = xfs.length - 1; changed = true; return memoF[key];
      },
      xml: function () {
        if (!changed) return styles;
        var out = styles.replace(m[0], '<cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs>');
        if (nuevo3) {
          var nf = '<numFmt numFmtId="' + id3 + '" formatCode="0.000"/>';
          var mm = /<numFmts count="(\d+)">/.exec(out);
          out = mm ? out.replace(mm[0], '<numFmts count="' + (+mm[1] + 1) + '">' + nf) : out.replace(/<fonts\b/, '<numFmts count="1">' + nf + '</numFmts><fonts');
        }
        return out;
      }
    };
  }
  async function scp013(baseBytes, ciclos, opt) {
    opt = opt || {};
    var zip = await load(baseBytes);
    var wb = await zip.file('xl/workbook.xml').async('string');
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var ct = await zip.file('[Content_Types].xml').async('string');
    var tplName = opt.plantilla || 'Noviembre 2026';
    var tplPath = sheetPathByName(wb, rels, tplName);
    if (!tplPath) throw new Error('No se encontró la hoja plantilla "' + tplName + '"');
    var tplXml = await zip.file(tplPath).async('string');
    var tplRelsPath = tplPath.replace('worksheets/', 'worksheets/_rels/') + '.rels';
    var tplRels = await zip.file(tplRelsPath).async('string');
    var drawTarget = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(tplRels)[1];
    var printTarget = (/Target="\.\.\/printerSettings\/(printerSettings\d+\.bin)"/.exec(tplRels) || [])[1];
    var drawXml = await zip.file('xl/drawings/' + drawTarget).async('string');
    var drawRels = await zip.file('xl/drawings/_rels/' + drawTarget + '.rels').async('string');
    var printBin = printTarget ? await zip.file('xl/printerSettings/' + printTarget).async('uint8array') : null;

    var sheetFiles = Object.keys(zip.files).filter(function (f) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(f); });
    var nextSheet = Math.max.apply(null, sheetFiles.map(function (f) { return +/(\d+)\.xml$/.exec(f)[1]; })) + 1;
    var drawFiles = Object.keys(zip.files).filter(function (f) { return /^xl\/drawings\/drawing\d+\.xml$/.test(f); });
    var nextDraw = Math.max.apply(null, drawFiles.map(function (f) { return +/(\d+)\.xml$/.exec(f)[1]; })) + 1;
    var printFiles = Object.keys(zip.files).filter(function (f) { return /^xl\/printerSettings\/printerSettings\d+\.bin$/.test(f); });
    var nextPrint = printFiles.length ? Math.max.apply(null, printFiles.map(function (f) { return +/(\d+)\.bin$/.exec(f)[1]; })) + 1 : 1;
    var nextRid = Math.max.apply(null, (rels.match(/Id="rId(\d+)"/g) || []).map(function (s) { return +/\d+/.exec(s)[0]; })) + 1;
    var nextSheetId = Math.max.apply(null, (wb.match(/sheetId="(\d+)"/g) || []).map(function (s) { return +/\d+/.exec(s)[0]; })) + 1;

    // quitar selección de pestañas existentes
    for (var i = 0; i < sheetFiles.length; i++) {
      var sx = await zip.file(sheetFiles[i]).async('string');
      if (sx.indexOf('tabSelected="1"') >= 0) zip.file(sheetFiles[i], sx.replace(/ tabSelected="1"/, ''));
    }
    tplXml = tplXml.replace(/ tabSelected="1"/, '');
    var existingNames = []; wb.replace(/<sheet name="([^"]*)"/g, function (_, n) { existingNames.push(n); });
    var stylesXml = zip.file('xl/styles.xml') ? await zip.file('xl/styles.xml').async('string') : null, DS = stylesXml ? dateStyler(stylesXml) : null;

    if (DS) tplXml = uniformaFuentes(tplXml, DS, 7, 24);
    for (var k = 0; k < ciclos.length; k++) {
      var cy = ciclos[k], name = cy.hoja, base = name, dup = 2;
      while (existingNames.indexOf(esc(name)) >= 0) name = base + ' (' + (dup++) + ')';
      existingNames.push(esc(name));
      var xml = buildScpSheet(tplXml, cy, k === ciclos.length - 1, DS ? DS.fix : null);
      var sp = 'xl/worksheets/sheet' + nextSheet + '.xml';
      zip.file(sp, xml);
      var dn = 'drawing' + nextDraw + '.xml';
      zip.file('xl/drawings/' + dn, drawXml);
      zip.file('xl/drawings/_rels/' + dn + '.rels', drawRels);
      var srels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/' + dn + '"/>' +
        (printBin ? '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings' + nextPrint + '.bin"/>' : '') + '</Relationships>';
      if (!printBin) xml = xml.replace(/ r:id="rId1"/, '');
      zip.file('xl/worksheets/_rels/sheet' + nextSheet + '.xml.rels', srels);
      if (printBin) zip.file('xl/printerSettings/printerSettings' + nextPrint + '.bin', printBin);
      ct = ct.replace('</Types>', '<Override PartName="/' + sp + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/' + dn + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
      rels = rels.replace('</Relationships>', '<Relationship Id="rId' + nextRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + nextSheet + '.xml"/></Relationships>');
      wb = wb.replace('</sheets>', '<sheet name="' + esc(name).replace(/&amp;/g, '&amp;') + '" sheetId="' + nextSheetId + '" r:id="rId' + nextRid + '"/></sheets>');
      var idx = (wb.match(/<sheet name=/g) || []).length - 1;
      var q = "'" + name.replace(/'/g, "''") + "'";
      var lastRow = 30 + Math.max(0, cy.filas.length - 18);
      var dnames = '<definedName name="_xlnm.Print_Area" localSheetId="' + idx + '">' + esc(q) + '!$A$1:$Q$' + lastRow + '</definedName>' +
                   '<definedName name="_xlnm.Print_Titles" localSheetId="' + idx + '">' + esc(q) + '!$1:$6</definedName>';
      if (wb.indexOf('</definedNames>') >= 0) wb = wb.replace('</definedNames>', dnames + '</definedNames>');
      else wb = wb.replace('</sheets>', '</sheets><definedNames>' + dnames + '</definedNames>');
      nextSheet++; nextDraw++; nextPrint++; nextRid++; nextSheetId++;
    }
    var total = (wb.match(/<sheet name=/g) || []).length;
    wb = wb.replace(/activeTab="\d+"/, 'activeTab="' + (total - 1) + '"');
    if (DS) zip.file('xl/styles.xml', DS.xml());
    var r2 = rmCalcChain(zip, ct, rels); ct = r2.ct; rels = r2.wbRels;
    wb = fullCalc(wb);
    zip.file('xl/workbook.xml', wb); zip.file('xl/_rels/workbook.xml.rels', rels); zip.file('[Content_Types].xml', ct);
    if (zip.file('docProps/app.xml')) zip.file('docProps/app.xml', stripProps(await zip.file('docProps/app.xml').async('string')));
    return out(zip);
  }

  /* En la plantilla original algunas celdas de las filas de datos quedaron con otra letra (p. ej. SCP-FOR-013, columnas F y G,
     filas 18 y 19, en "Aptos Narrow 11" en vez de "Nexa Light 10"). Se deja en cada columna la letra que usa la mayoría de sus filas,
     sin tocar bordes, rellenos ni formatos. */
  function uniformaFuentes(xml, DS, r0, r1) {
    var porCol = {}, celdas = [];
    xml.replace(/<c r="([A-Z]+)(\d+)"([^>]*?)(\/?>)/g, function (m, col, row, attrs) {
      row = +row; if (row < r0 || row > r1) return m;
      var sid = (/ s="(\d+)"/.exec(attrs) || [0, '0'])[1], f = DS.fontOf(sid);
      (porCol[col] = porCol[col] || {})[f] = ((porCol[col] || {})[f] || 0) + 1; celdas.push(1); return m;
    });
    var mayor = {};
    Object.keys(porCol).forEach(function (col) { var o = porCol[col], best = null; Object.keys(o).forEach(function (f) { if (best === null || o[f] > o[best]) best = f; }); mayor[col] = best; });
    return xml.replace(/<c r="([A-Z]+)(\d+)"([^>]*?)(\/?>)/g, function (m, col, row, attrs, end) {
      row = +row; if (row < r0 || row > r1) return m;
      var sm = / s="(\d+)"/.exec(attrs), sid = sm ? sm[1] : '0', f = DS.fontOf(sid), want = mayor[col];
      if (want === undefined || f === want) return m;
      var ns = DS.withFont(sid, want);
      return '<c r="' + col + row + '"' + (sm ? attrs.replace(/ s="\d+"/, ' s="' + ns + '"') : attrs + ' s="' + ns + '"') + end;
    });
  }

  function buildScpSheet(tpl, cy, selected, fixDate) {
    var S = splitSheet(tpl), filas = cy.filas || [];
    var N = Math.max(18, filas.length), ex = N - 18, last = 6 + N, T0 = 25 + ex, T1 = 26 + ex;
    var head = S.head.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:R' + (34 + ex) + '"/>')
      .replace(/<sheetView /, '<sheetView ' + (selected ? 'tabSelected="1" ' : ''))
      .replace(/ topLeftCell="[^"]*"/, '')
      .replace(/<selection [^>]*\/>/, '<selection activeCell="A7" sqref="A7"/>');
    var rows = [];
    for (var r = 1; r <= 6; r++) {
      var x = S.rows[r];
      if (r === 3) { x = setCell(x, 'C', function (ref, s) { return cStr(ref, s, cy.encargado); }); x = setCell(x, 'Q', function (ref, s) { return cStr(ref, s, cy.tarjeta); }); }
      if (r === 4) x = setCell(x, 'C', function (ref, s) { return cStr(ref, s, cy.proyecto); });
      rows.push(x);
    }
    for (var i = 0; i < N; i++) {
      r = 7 + i; var tr = Math.min(7 + i, 24), st = rowStyles(S.rows[tr]), f = filas[i] || {};
      var L = tr <= 17 ? '+M' + r + '*0.13' : '+I' + r + '*0.13';
      var M = tr <= 18 ? '+(I' + r + '-J' + r + '-K' + r + ')/1.13' : '+I' + r + '-(SUM(J' + r + ':L' + r + '))';
      var Q = r === 7 ? 'G' + T1 + '+C7-I7' : '+C' + r + '+Q' + (r - 1) + '-I' + r;
      rows.push(rowOpen(S.rows[tr], r) +
        cNum('A' + r, st.A, f.nRecarga) + cNum('B' + r, f.fechaRecarga && fixDate ? fixDate(st.B) : st.B, f.fechaRecarga ? serial(f.fechaRecarga) : null) + cNum('C' + r, st.C, f.montoRecarga) +
        cNum('D' + r, f.fechaUso && fixDate ? fixDate(st.D) : st.D, f.fechaUso ? serial(f.fechaUso) : null) + cStr('E' + r, st.E, f.estacion) + cStr('F' + r, st.F, f.codigo) + cStr('G' + r, st.G, f.sello) +
        cNum('H' + r, st.H, f.galones) + cNum('I' + r, st.I, f.valor) +
        cF('J' + r, st.J, '0.2*H' + r) + cF('K' + r, st.K, '0.1*H' + r) + cF('L' + r, st.L, L) + cF('M' + r, st.M, M) +
        cF('N' + r, st.N, 'IFERROR(I' + r + '/H' + r + '," ")') + cStr('O' + r, st.O, f.placa) + cF('P' + r, st.P, 'H' + r) + cF('Q' + r, st.Q, Q) +
        (st.R ? '<c r="R' + r + '" s="' + st.R + '"/>' : '') + '</row>');
    }
    // totales
    var t25 = moveRow(S.rows[25], 25, T0), t26 = moveRow(S.rows[26], 26, T1);
    t26 = setCell(t26, 'C', function (ref, s) { return cF(ref, s, 'SUM(C7:C' + T0 + ')'); });
    t26 = setCell(t26, 'G', function (ref, s) { return cNum(ref, s, Math.round(Number(cy.saldoInicial || 0) * 100) / 100); });
    t26 = setCell(t26, 'H', function (ref, s) { return cF(ref, s, 'SUM(H7:H' + last + ')'); });
    t26 = setCell(t26, 'I', function (ref, s) { return cF(ref, s, 'SUM(I7:I' + last + ')'); });
    t26 = setCell(t26, 'N', function (ref, s) { return cF(ref, s, 'G' + T1 + '+C' + T1 + '-I' + T1); });
    t26 = setCell(t26, 'P', function (ref, s) { return cF(ref, s, 'SUM(P7:P' + T0 + ')'); });
    t26 = setCell(t26, 'Q', function (ref, s) { return cF(ref, s, '+Q' + last); });
    rows.push(t25, t26);
    S.order.filter(function (n) { return n > 26; }).forEach(function (n) { rows.push(moveRow(S.rows[n], n, n + ex)); });
    var tail = S.tail.replace(/<mergeCell ref="([^"]+)"\/>/g, function (m, ref) { return '<mergeCell ref="' + shiftRange(ref, ex, 25) + '"/>'; })
      .replace(/<brk id="24"/, '<brk id="' + last + '"');
    return head + '<sheetData>' + rows.join('') + '</sheetData>' + tail;
  }

  /* =================================================================
     SCP-FOR-008 — Bitácora de control (una por ciclo, páginas de 6 filas)
     b: {proyecto, ubicacion, encargado, numero,
         filas:[{last4, fecha, tipo, placa, equipo, galones, actividad, entrega, recibe}]}
     ================================================================= */
  var BLOCK = 27, PAGE_ROWS = 6;
  async function bitacora(baseBytes, b) {
    var zip = await load(baseBytes);
    var wb = await zip.file('xl/workbook.xml').async('string');
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var ct = await zip.file('[Content_Types].xml').async('string');
    var path = sheetPathByName(wb, rels, 'Bitácora de control');
    var xml = await zip.file(path).async('string');
    var S = splitSheet(xml), filas = b.filas || [], P = Math.max(1, Math.ceil(filas.length / PAGE_ROWS));
    var stylesB = zip.file('xl/styles.xml') ? await zip.file('xl/styles.xml').async('string') : null, DSB = stylesB ? dateStyler(stylesB) : null;
    var rows = [];
    for (var p = 0; p < P; p++) {
      var o = p * BLOCK;
      for (var r = 1; r <= BLOCK; r++) {
        if (!S.rows[r]) continue;
        var x = S.rows[r];
        if (r === 4) x = setCell(x, 'D', function (ref, s) { return cStr(ref, s, b.proyecto); });
        if (r === 5) x = setCell(x, 'D', function (ref, s) { return cStr(ref, s, b.ubicacion); });
        if (r === 6) { x = setCell(x, 'D', function (ref, s) { return cStr(ref, s, b.encargado); }); x = setCell(x, 'K', function (ref, s) { return cNum(ref, s, b.numero); }); }
        if (r >= 10 && r <= 15) {
          var f = filas[p * PAGE_ROWS + (r - 10)];
          if (f) {
            var st = rowStyles(x);
            x = rowOpen(x, r) + cStr('A' + r, st.A, f.last4) + cNum('B' + r, st.B, f.fecha ? serial(f.fecha) : null) + cStr('C' + r, st.C, f.tipo) +
              cStr('D' + r, st.D, f.placa) + cStr('E' + r, st.E, f.equipo) + cNum('F' + r, DSB ? DSB.fix3(st.F) : st.F, f.galones) + cStr('G' + r, st.G, f.actividad) +
              cStr('H' + r, st.H, f.entrega) + '<c r="I' + r + '" s="' + st.I + '"/>' + cStr('J' + r, st.J, f.recibe) + '<c r="K' + r + '" s="' + st.K + '"/></row>';
          }
        }
        rows.push(o ? moveRow(x, r, r + o) : x);
      }
    }
    var lastRow = P * BLOCK;
    var head = S.head.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:P' + lastRow + '"/>')
      .replace(/<selection [^>]*\/>/, '<selection activeCell="A10" sqref="A10"/>').replace(/ topLeftCell="[^"]*"/, '');
    var tail = S.tail;
    // celdas combinadas del bloque 1 repetidas por página
    var merges = []; tail.replace(/<mergeCell ref="([^"]+)"\/>/g, function (_, ref) { var r1 = +/\d+/.exec(ref)[0]; if (r1 <= BLOCK) merges.push(ref); });
    var mAll = []; for (p = 0; p < P; p++) merges.forEach(function (ref) { mAll.push('<mergeCell ref="' + shiftRange(ref, p * BLOCK, 1) + '"/>'); });
    tail = tail.replace(/<mergeCells count="\d+">[\s\S]*?<\/mergeCells>/, '<mergeCells count="' + mAll.length + '">' + mAll.join('') + '</mergeCells>');
    // formato condicional: solo bloque 1, extendido a cada página
    tail = tail.replace(/<conditionalFormatting sqref="([^"]+)">([\s\S]*?)<\/conditionalFormatting>/g, function (m, sq, inner) {
      var r1 = +/\d+/.exec(sq)[0]; if (r1 > BLOCK) return '';
      var all = []; for (var q = 0; q < P; q++) all.push(sq.split(' ').map(function (s) { return shiftRange(s, q * BLOCK, 1); }).join(' '));
      return '<conditionalFormatting sqref="' + all.join(' ') + '">' + inner + '</conditionalFormatting>';
    });
    // validaciones de datos
    tail = tail.replace(/<xm:sqref>([^<]+)<\/xm:sqref>/g, function (m, sq) {
      var base = sq.split(' ').filter(function (s) { return +/\d+/.exec(s)[0] <= BLOCK; }), all = [];
      for (var q = 0; q < P; q++) base.forEach(function (s) { all.push(shiftRange(s, q * BLOCK, 1)); });
      return '<xm:sqref>' + all.join(' ') + '</xm:sqref>';
    });
    // saltos de página por bitácora
    if (P > 1) {
      var brks = []; for (p = 1; p < P; p++) brks.push('<brk id="' + (p * BLOCK) + '" max="16383" man="1"/>');
      tail = tail.replace(/(<\/headerFooter>|<headerFooter\/>)/, '$1<rowBreaks count="' + (P - 1) + '" manualBreakCount="' + (P - 1) + '">' + brks.join('') + '</rowBreaks>');
    }
    zip.file(path, head + '<sheetData>' + rows.join('') + '</sheetData>' + tail);
    // logo en cada página
    var sRels = await zip.file(path.replace('worksheets/', 'worksheets/_rels/') + '.rels').async('string');
    var dn = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(sRels)[1];
    var dx = await zip.file('xl/drawings/' + dn).async('string');
    var anchors = dx.match(/<xdr:twoCellAnchor[\s\S]*?<\/xdr:twoCellAnchor>/g) || [];
    if (anchors.length) {
      var a0 = anchors[0], na = [];
      for (p = 0; p < P; p++) {
        na.push(a0.replace(/<xdr:row>(\d+)<\/xdr:row>/g, function (_, n) { return '<xdr:row>' + (+n + p * BLOCK) + '</xdr:row>'; })
          .replace(/<xdr:cNvPr id="\d+" name="[^"]*"/, '<xdr:cNvPr id="' + (2 + p) + '" name="Imagen ' + (1 + p) + '"')
          .replace(/<a16:creationId [^>]*\/>/, ''));
      }
      dx = dx.replace(/<xdr:twoCellAnchor[\s\S]*<\/xdr:twoCellAnchor>/, na.join(''));
      zip.file('xl/drawings/' + dn, dx);
    }
    // firmas dentro de su celda: quien entrega (columna I, firmada por bitácora en el panel) y quien recibe (columna K, app de campo)
    var fir = [];
    for (p = 0; p < P; p++) for (var q = 0; q < PAGE_ROWS; q++) {
      var ff = filas[p * PAGE_ROWS + q]; if (!ff) continue;
      if (ff.firmaE && ff.firmaE.bytes) fir.push({ row: 10 + q + p * BLOCK, f: ff.firmaE, col: 9, descr: 'Firma de quien entrega' });
      if (ff.firma && ff.firma.bytes) fir.push({ row: 10 + q + p * BLOCK, f: ff.firma, col: 11, descr: 'Firma de quien recibe' });
    }
    if (fir.length) {
      var anchoCol = function (n, def) { var mw = /<col min="(\d+)" max="(\d+)" width="([\d.]+)"/g, cm, w = def; while ((cm = mw.exec(S.head))) { if (+cm[1] <= n && +cm[2] >= n) w = +cm[3]; } return w; };
      var colWs = { 9: anchoCol(9, 20), 11: anchoCol(11, 37.21875) };
      var rowPt = +((/ ht="([\d.]+)"/.exec(S.rows[10] || '') || [0, 130])[1]);
      var ch = Math.round(rowPt * 12700), padY = Math.round(ch * 0.1);
      var drRelsPath = 'xl/drawings/_rels/' + dn + '.rels', drr = await zip.file(drRelsPath).async('string'), anc = [], medios = {};
      fir.forEach(function (it, k) {
        var cw = Math.round((colWs[it.col] * 7 + 5) * 9525), padX = Math.round(cw * 0.06);
        var bw = cw - 2 * padX, bh = ch - 2 * padY, ar = (it.f.w || 3) / (it.f.h || 1), w = bw, h = Math.round(bw / ar);
        if (h > bh) { h = bh; w = Math.round(bh * ar); }
        var ox = padX + Math.round((bw - w) / 2), oy = padY + Math.round((bh - h) / 2), rid = medios[it.f.bytes.length + '|' + it.col + '|' + it.f.w];
        if (!rid || it.col === 11) {   // la firma de quien entrega es la misma en todas las filas: se guarda una sola vez
          rid = 'rIdFirma' + (k + 1); var nm = 'firma' + (k + 1) + '.png';
          zip.file('xl/media/' + nm, it.f.bytes);
          drr = drr.replace('</Relationships>', '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/' + nm + '"/></Relationships>');
          medios[it.f.bytes.length + '|' + it.col + '|' + it.f.w] = rid;
        }
        anc.push('<xdr:oneCellAnchor><xdr:from><xdr:col>' + (it.col - 1) + '</xdr:col><xdr:colOff>' + ox + '</xdr:colOff><xdr:row>' + (it.row - 1) + '</xdr:row><xdr:rowOff>' + oy + '</xdr:rowOff></xdr:from>' +
          '<xdr:ext cx="' + w + '" cy="' + h + '"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (100 + k) + '" name="Firma ' + (k + 1) + '" descr="' + it.descr + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
          '<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
          '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>');
      });
      dx = dx.replace('</xdr:wsDr>', anc.join('') + '</xdr:wsDr>');
      zip.file('xl/drawings/' + dn, dx); zip.file(drRelsPath, drr);
    }
    var r2 = rmCalcChain(zip, ct, rels);
    if (DSB) zip.file('xl/styles.xml', DSB.xml());
    zip.file('[Content_Types].xml', r2.ct); zip.file('xl/_rels/workbook.xml.rels', r2.wbRels); zip.file('xl/workbook.xml', fullCalc(wb));
    return out(zip);
  }

  /* =================================================================
     CONTROL COMBUSTIBLE — agrega filas nuevas a TablaCombustible
     filas: [{bit, fecha, tarjeta, personal, placa, asignado, gastado, galones,
              km, tipo, estacion, codigo, sello}]
     ================================================================= */
  async function control(baseBytes, filas) {
    var zip = await load(baseBytes);
    var wb = await zip.file('xl/workbook.xml').async('string');
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var ct = await zip.file('[Content_Types].xml').async('string');
    var path = sheetPathByName(wb, rels, 'CONTROL COMBUSTIBLE');
    var xml = await zip.file(path).async('string');
    var tblFile = null, tbl = null, files = Object.keys(zip.files).filter(function (f) { return /^xl\/tables\/table\d+\.xml$/.test(f); });
    for (var i = 0; i < files.length; i++) { var t = await zip.file(files[i]).async('string'); if (/name="TablaCombustible"/.test(t)) { tblFile = files[i]; tbl = t; } }
    var ref = /ref="A2:U(\d+)"/.exec(tbl), lastOld = +ref[1];
    var S = splitSheet(xml), st = rowStyles(S.rows[lastOld]), tplOpen = S.rows[lastOld];
    var newRows = {};
    filas.forEach(function (f, k) {
      var r = lastOld + 1 + k, p = r - 1;
      newRows[r] = rowOpen(tplOpen, r) +
        cF('A' + r, st.A, 'ROW()-2') + cNum('B' + r, st.B, f.bit) + cNum('C' + r, st.C, f.fecha ? serial(f.fecha) : null) + cStr('D' + r, st.D, f.tarjeta) +
        cStr('E' + r, st.E, f.personal) + cStr('F' + r, st.F, f.placa) + cNum('G' + r, st.G, f.asignado) + cNum('H' + r, st.H, f.gastado) +
        cF('I' + r, st.I, 'IF(H' + r + '=0,"",SUMIFS($G$3:G' + r + ',$D$3:D' + r + ',D' + r + ')-SUMIFS($H$3:H' + r + ',$D$3:D' + r + ',D' + r + '))') +
        cF('J' + r, st.J, 'IFERROR(H' + r + '/K' + r + ',"")') + cNum('K' + r, st.K, f.galones) +
        (blank(f.km) ? cStr('L' + r, st.L, '-') : cNum('L' + r, st.L, f.km)) + cStr('M' + r, st.M, f.tipo) + cStr('N' + r, st.N, f.estacion) +
        cArr('O' + r, st.O, 'IFERROR(_xlfn.XLOOKUP(TRIM(TablaCombustible[[#This Row],[Estación de combustible ]]),TRIM(TablaEstaciones[Estación de combustible]),TablaEstaciones[Propietario]),"")') +
        cF('P' + r, st.P, 'IF(H' + r + '=0,"",P' + p + '+H' + r + ')') +
        cF('Q' + r, st.Q, 'IF(TRIM(TablaCombustible[[#This Row],[CODIGO DE GENERACION ]])="","",RIGHT(TRIM(TablaCombustible[[#This Row],[CODIGO DE GENERACION ]]),4))', 'str') +
        cStr('R' + r, st.R, f.codigo) + cStr('S' + r, st.S, f.sello) +
        cF('T' + r, st.T, 'IF(ROW()=3,"",IFERROR(IF(OR($L' + r + '="-",$L' + r + '="",COUNTIF($F$3:F' + p + ',$F' + r + ')=0),"",($L' + r + '-_xlfn.MAXIFS($L$3:L' + p + ',$F$3:F' + p + ',$F' + r + '))/$K' + r + '),""))') +
        cF('U' + r, st.U, 'IF($T' + r + '="","",IF($T' + r + '<0,"⚠ KM MENOR AL HISTÓRICO",IF($T' + r + '>100,"⚠ RENDIMIENTO ATÍPICO","OK")))', 'str') + '</row>';
    });
    var lastNew = lastOld + filas.length;
    var allRows = Object.keys(S.rows).map(Number).concat(Object.keys(newRows).map(Number)).filter(function (v, i, a) { return a.indexOf(v) === i; }).sort(function (a, b) { return a - b; });
    var body = allRows.map(function (r) { return newRows[r] || S.rows[r]; }).join('');
    var dimMax = Math.max(lastNew, +(/<dimension ref="A1:[A-Z]+(\d+)"/.exec(S.head) || [0, 0])[1]);
    var head = S.head.replace(/<dimension ref="A1:([A-Z]+)\d+"\/>/, '<dimension ref="A1:$1' + dimMax + '"/>').replace(/ topLeftCell="[^"]*"/, '')
      .replace(/<selection [^>]*\/>/, '<selection activeCell="E' + (lastNew + 1) + '" sqref="E' + (lastNew + 1) + '"/>');
    var reOld = new RegExp('(\\$?[A-Z]{1,2}\\$?[23]:\\$?[A-Z]{1,2}\\$?)' + lastOld + '(?![0-9])', 'g');
    var tail = S.tail.replace(reOld, '$1' + lastNew);
    zip.file(path, head + '<sheetData>' + body + '</sheetData>' + tail);
    zip.file(tblFile, tbl.replace(/ref="A2:U\d+"/g, 'ref="A2:U' + lastNew + '"'));
    var r2 = rmCalcChain(zip, ct, rels);
    zip.file('[Content_Types].xml', r2.ct); zip.file('xl/_rels/workbook.xml.rels', r2.wbRels); zip.file('xl/workbook.xml', fullCalc(wb));
    return out(zip);
  }


  /* SCP-FOR-014 Solicitud de combustible: encabezado + una fila por vehículo (la plantilla trae 3; se agregan o quitan filas) */
  async function solicitud014(baseBytes, d) {
    var zip = await load(baseBytes);
    var wb = await zip.file('xl/workbook.xml').async('string');
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var ct = await zip.file('[Content_Types].xml').async('string');
    var path = sheetPathByName(wb, rels, 'SOLICITUD') || 'xl/worksheets/sheet1.xml';
    var xml = await zip.file(path).async('string');
    var S = splitSheet(xml), filas = (d.filas || []).length ? d.filas : [{}], N = filas.length, dlt = N - 3, R0 = 10, RL = 9 + N;
    var put = function (r, col, mk) { S.rows[r] = setCell(S.rows[r], col, mk); };
    put(1, 'H', function (ref, st) { return cStr(ref, st, '003'); });
    put(4, 'C', function (ref, st) { return cStr(ref, st, d.proyecto); });
    put(5, 'C', function (ref, st) { return cStr(ref, st, d.ubicacion); });
    put(6, 'C', function (ref, st) { return cStr(ref, st, d.tarjeta); });
    put(7, 'C', function (ref, st) { return cStr(ref, st, d.solicitante); });
    put(4, 'H', function (ref, st) { return cNum(ref, st, d.fecha ? serial(d.fecha) : null); });
    put(6, 'H', function (ref, st) { return cStr(ref, st, d.numero); });
    var tpl = S.rows[R0], st = rowStyles(tpl), total = 0, nuevas = {};
    filas.forEach(function (f, i) {
      var r = R0 + i, gal = Number(f.galones) || 0, pr = Number(f.precio) || 0, v = Math.round(gal * pr * 100) / 100; total += v;
      nuevas[r] = rowOpen(tpl, r) + cNum('A' + r, st.A, i + 1) + cStr('B' + r, st.B, f.descripcion) + cStr('C' + r, st.C, f.actividad) + cStr('D' + r, st.D, f.tipo) +
        cNum('E' + r, st.E, gal || null) + cNum('F' + r, st.F, pr || null) +
        '<c r="G' + r + '" s="' + st.G + '"><f>F' + r + '*E' + r + '</f><v>' + v + '</v></c><c r="H' + r + '" s="' + (st.H || '0') + '"/></row>';
    });
    var body = [];
    S.order.forEach(function (r) {
      if (r < R0) body.push(S.rows[r]);
      else if (r === R0) for (var k = 0; k < N; k++) body.push(nuevas[R0 + k]);
      else if (r > 12) {
        var row = moveRow(S.rows[r], r, r + dlt);
        if (r === 13) row = row.replace(/<c r="G(\d+)" s="(\d+)"><f>SUM\(G10:H12\)<\/f><v><\/v><\/c>/, function (m0, rr, ss) { return '<c r="G' + rr + '" s="' + ss + '"><f>SUM(G10:H' + RL + ')</f><v>' + Math.round(total * 100) / 100 + '</v></c>'; });
        body.push(row);
      }
    });
    var tail = S.tail.replace(/<mergeCell ref="G1[0-2]:H1[0-2]"\/>/g, '').replace(/<mergeCell ref="([^"]+)"\/>/g, function (m0, ref) { return '<mergeCell ref="' + shiftRange(ref, dlt, 13) + '"/>'; });
    var mg = ''; for (var k2 = 0; k2 < N; k2++) mg += '<mergeCell ref="G' + (R0 + k2) + ':H' + (R0 + k2) + '"/>';
    tail = tail.replace(/<mergeCells count="\d+">/, function () { return '<mergeCells count="' + ((tail.match(/<mergeCell /g) || []).length + N) + '">' + mg; });
    var ajusta = function (q) { return q.split(' ').map(function (t) { var m = /^(\$?[A-Z]+\$?)(1[01]):(\$?[A-Z]+\$?)12$/.exec(t); return m ? m[1] + Math.min(+m[2], RL) + ':' + m[3] + RL : shiftRange(t, dlt, 13); }).join(' '); };
    tail = tail.replace(/sqref="([^"]+)"/g, function (m0, q) { return 'sqref="' + ajusta(q) + '"'; }).replace(/<xm:sqref>([^<]+)<\/xm:sqref>/g, function (m0, q) { return '<xm:sqref>' + ajusta(q) + '</xm:sqref>'; });
    tail = tail.replace(/<rowBreaks[\s\S]*?<\/rowBreaks>/, '');
    var head = S.head.replace(/<dimension ref="A1:([A-Z]+)(\d+)"\/>/, function (m0, c, n) { return '<dimension ref="A1:' + c + (+n + dlt) + '"/>'; });
    zip.file(path, head + '<sheetData>' + body.join('') + '</sheetData>' + tail);
    wb = wb.replace(/(<definedName name="_xlnm\.Print_Area"[^>]*>[^<]*?\$A\$1:\$H\$)(\d+)/, function (m0, a, n) { return a + (+n + dlt); });
    if (zip.file('xl/calcChain.xml')) { var r2 = rmCalcChain(zip, ct, rels); zip.file('[Content_Types].xml', r2.ct); zip.file('xl/_rels/workbook.xml.rels', r2.wbRels); }
    zip.file('xl/workbook.xml', fullCalc(wb));
    return out(zip);
  }
  var api = { scp013: scp013, bitacora: bitacora, control: control, solicitud014: solicitud014, serial: serial };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.XGen = api;
})(typeof window !== 'undefined' ? window : globalThis);
