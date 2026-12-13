/* =====================================================================
   Combustible CES — núcleo compartido (API Supabase, ciclos, formatos)
   ===================================================================== */
(function (W) {
  'use strict';
  var CFG = {
    url: 'https://fiiwhacqdahuzikxcrzw.supabase.co',
    key: 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZpaXdoYWNxZGFodXppa3hjcnp3Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3OTcwOTA5MDMsImV4cCI6MjExMjY2NjkwM30.ez491wthAYx2DB2OVymsdAxuCzZ8jWoitVORVdm8eJc'
  };
  var MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  var MES3 = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

  function rpc(fn, args, timeoutMs) {
    var ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var t = ctl ? setTimeout(function () { ctl.abort(); }, timeoutMs || 20000) : null;
    return fetch(CFG.url + '/rest/v1/rpc/' + fn, {
      method: 'POST', signal: ctl ? ctl.signal : undefined,
      headers: { 'apikey': CFG.key, 'Authorization': 'Bearer ' + CFG.key, 'Content-Type': 'application/json' },
      body: JSON.stringify(args || {})
    }).then(function (r) {
      if (t) clearTimeout(t);
      return r.text().then(function (txt) {
        var j; try { j = JSON.parse(txt); } catch (e) { j = null; }
        if (!r.ok) { var e = new Error((j && (j.message || j.hint)) || ('Error del servidor (' + r.status + ')')); e.server = true; throw e; }
        return j;
      });
    }, function (err) { if (t) clearTimeout(t); var e = new Error('Sin conexión con el servidor'); e.offline = true; throw e; });
  }

  /* ---------- fechas (ISO yyyy-mm-dd, sin zona) ---------- */
  function hoyISO() { var d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
  function iso(y, m, d) { var x = new Date(Date.UTC(y, m, d)); return x.toISOString().slice(0, 10); }
  function parts(s) { var p = String(s).slice(0, 10).split('-').map(Number); return { y: p[0], m: p[1] - 1, d: p[2] }; }
  function addDays(s, n) { var p = parts(s); return iso(p.y, p.m, p.d + n); }
  function diffDays(a, b) { var A = parts(a), B = parts(b); return (Date.UTC(B.y, B.m, B.d) - Date.UTC(A.y, A.m, A.d)) / 86400000; }
  function fmtFecha(s) { if (!s) return '—'; var p = parts(s); return String(p.d).padStart(2, '0') + '/' + String(p.m + 1).padStart(2, '0') + '/' + p.y; }
  function fmtCorta(s) { if (!s) return '—'; var p = parts(s); return p.d + ' ' + MES3[p.m] + ' ' + String(p.y).slice(2); }

  /* ---------- ciclos de tarjeta (20 al 19) ---------- */
  function cicloInicio(s) { var p = parts(s); return p.d >= 20 ? iso(p.y, p.m, 20) : iso(p.y, p.m - 1, 20); }
  function ciclo(s, base) {
    var ini = cicloInicio(s), p = parts(ini), fin = iso(p.y, p.m + 1, 19), pf = parts(fin), b = parts(cicloInicio(base || '2025-05-20'));
    return { inicio: ini, fin: fin, hoja: MESES[pf.m] + ' ' + pf.y, numero: (p.y - b.y) * 12 + (p.m - b.m) + 1, clave: ini };
  }
  function ciclosEntre(desde, hasta, base) {
    var out = [], c = ciclo(desde, base);
    while (c.inicio <= hasta) { out.push(c); c = ciclo(addDays(c.fin, 1), base); }
    return out;
  }

  /* ---------- formatos ---------- */
  function usd(n, d) { if (n === null || n === undefined || isNaN(n)) return '—'; d = d === undefined ? 2 : d; return (n < 0 ? '−$' : '$') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }); }
  function nf(n, d) { if (n === null || n === undefined || isNaN(n)) return '—'; d = d === undefined ? 1 : d; return Number(n).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }); }
  function esc(s) { return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function uuidOk(s) { return /^[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}$/i.test(String(s || '').trim()); }
  function tipoBitacora(c) { return { DIESEL: 'Diesel', REGULAR: 'Gasolina Regular', SUPER: 'Gasolina Super' }[c] || c; }

  /* ---------- lectura del QR del DTE (Hacienda) ---------- */
  function parseDTE(text) {
    var t = String(text || '').trim(), out = {};
    try {
      var u = new URL(t);
      var q = u.searchParams;
      out.codigo = q.get('codGen') || q.get('codigoGeneracion') || q.get('codgen') || null;
      out.fecha = q.get('fechaEmi') || q.get('fecEmi') || q.get('fechaEmision') || null;
    } catch (e) { /* no es URL */ }
    if (!out.codigo) { var m = /[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}/i.exec(t); if (m) out.codigo = m[0]; }
    if (out.codigo) out.codigo = out.codigo.toUpperCase();
    if (out.fecha && !/^\d{4}-\d{2}-\d{2}/.test(out.fecha)) out.fecha = null;
    if (out.fecha) out.fecha = out.fecha.slice(0, 10);
    out.raw = t;
    return out;
  }

  /* ---------- análisis de saldo y anticipación ---------- */
  function analisis(d, hoy) {
    hoy = hoy || hoyISO();
    var cfg = d.config || {}, cargas = (d.cargas || []).filter(function (c) { return !c.anulada; }), recargas = d.recargas || [];
    var ventana = Number(cfg.ventana_dias || 60), reserva = Number(cfg.reserva_pct || 15) / 100;
    var saldo = recargas.reduce(function (a, r) { return a + Number(r.monto); }, 0) - cargas.reduce(function (a, c) { return a + Number(c.monto); }, 0);
    var desde = addDays(hoy, -ventana + 1);
    var ultima = cargas.reduce(function (m, c) { return c.fecha > m ? c.fecha : m; }, '0000');
    // si no hay cargas recientes (datos atrasados) se usa la ventana que termina en la última carga
    var fin = ultima < desde ? ultima : hoy, ini = addDays(fin, -ventana + 1);
    var enVentana = cargas.filter(function (c) { return c.fecha >= ini && c.fecha <= fin; });
    var gastoVentana = enVentana.reduce(function (a, c) { return a + Number(c.monto); }, 0);
    var diario = gastoVentana / ventana;
    var autonomia = diario > 0 ? saldo / diario : Infinity;
    var agota = isFinite(autonomia) ? addDays(hoy, Math.max(0, Math.floor(autonomia))) : null;
    var cAct = ciclo(hoy, cfg.ciclo_base), diasAl20 = diffDays(hoy, addDays(cAct.fin, 1));
    var necesarioCiclo = diario * diasAl20;
    var necesarioProx = diario * (diasAl20 + 30) * (1 + reserva);
    var sugerida = Math.max(0, Math.ceil((necesarioProx - saldo) / 25) * 25);
    var rojo = Number(cfg.alerta_dias_rojo || 5), ambar = Number(cfg.alerta_dias_ambar || 10);
    var estado = autonomia < rojo || saldo <= 0 ? 'rojo' : autonomia < ambar || saldo < necesarioCiclo ? 'ambar' : 'verde';
    // por ciclo
    var porCiclo = {};
    cargas.forEach(function (c) { var k = ciclo(c.fecha, cfg.ciclo_base); var o = porCiclo[k.clave] || (porCiclo[k.clave] = { ciclo: k, gasto: 0, galones: 0, n: 0, recargas: 0 }); o.gasto += Number(c.monto); o.galones += Number(c.galones); o.n++; });
    recargas.forEach(function (r) { var k = ciclo(r.fecha, cfg.ciclo_base); var o = porCiclo[k.clave] || (porCiclo[k.clave] = { ciclo: k, gasto: 0, galones: 0, n: 0, recargas: 0 }); o.recargas += Number(r.monto); });
    var ciclos = Object.keys(porCiclo).sort().map(function (k) { return porCiclo[k]; });
    return { saldo: saldo, diario: diario, ventana: ventana, ventanaIni: ini, ventanaFin: fin, autonomia: autonomia, agota: agota, ciclo: cAct, diasAl20: diasAl20,
      necesarioCiclo: necesarioCiclo, necesarioProx: necesarioProx, sugerida: sugerida, estado: estado, reserva: reserva, ciclos: ciclos, ultima: ultima === '0000' ? null : ultima, datosAtrasados: ultima < desde };
  }

  /* saldo al inicio de una fecha (antes de ese día) */
  function saldoAntes(d, fecha) {
    var r = (d.recargas || []).filter(function (x) { return x.fecha < fecha; }).reduce(function (a, x) { return a + Number(x.monto); }, 0);
    var c = (d.cargas || []).filter(function (x) { return !x.anulada && x.fecha < fecha; }).reduce(function (a, x) { return a + Number(x.monto); }, 0);
    return Math.round((r - c) * 100) / 100;
  }

  /* ---------- íconos SVG (trazo 2 px) ---------- */
  var ICO = {
    fuel: '<path d="M3 22V4a2 2 0 0 1 2-2h7a2 2 0 0 1 2 2v18"/><line x1="2" y1="22" x2="15" y2="22"/><rect x="6" y="6" width="5" height="5" rx="1"/><path d="M14 9h2a2 2 0 0 1 2 2v6a1.5 1.5 0 0 0 3 0V8l-3-3"/>',
    card: '<rect x="1" y="4" width="22" height="16" rx="2"/><line x1="1" y1="10" x2="23" y2="10"/>',
    car: '<path d="M3 17V7a2 2 0 0 1 2-2h9l4 5h1a2 2 0 0 1 2 2v5h-2"/><circle cx="7.5" cy="17.5" r="2"/><circle cx="16.5" cy="17.5" r="2"/><line x1="9.5" y1="17.5" x2="14.5" y2="17.5"/>',
    qr: '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><path d="M14 14h3v3h-3zM20 14v.01M14 20h.01M17 17h4v4h-4"/>',
    cam: '<path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/>',
    pen: '<path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4z"/>',
    check: '<polyline points="20 6 9 17 4 12"/>',
    x: '<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>',
    alert: '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>',
    cloud: '<path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"/>',
    cloudOff: '<path d="M22.61 16.95A5 5 0 0 0 18 10h-1.26a8 8 0 0 0-7.05-6M5 5a8 8 0 0 0 4 15h9a5 5 0 0 0 1.7-.3"/><line x1="1" y1="1" x2="23" y2="23"/>',
    refresh: '<path d="M21 12a9 9 0 1 1-2.64-6.36"/><polyline points="21 3 21 9 15 9"/>',
    out: '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>',
    list: '<line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><circle cx="4" cy="6" r="1"/><circle cx="4" cy="12" r="1"/><circle cx="4" cy="18" r="1"/>',
    grid: '<rect x="3" y="3" width="7" height="9" rx="1.5"/><rect x="14" y="3" width="7" height="5" rx="1.5"/><rect x="14" y="12" width="7" height="9" rx="1.5"/><rect x="3" y="16" width="7" height="5" rx="1.5"/>',
    excel: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="9.5" y1="12.5" x2="14.5" y2="17.5"/><line x1="14.5" y1="12.5" x2="9.5" y2="17.5"/>',
    plus: '<line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/>',
    gear: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/>',
    users: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
    shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><polyline points="9 12 11 14 15 10"/>',
    cal: '<rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>',
    drop: '<path d="M12 2.69l5.66 5.66a8 8 0 1 1-11.31 0z"/>',
    trend: '<polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/>',
    send: '<line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/>',
    print: '<polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
    back: '<polyline points="15 18 9 12 15 6"/>',
    eye: '<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>',
    trash: '<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>',
    pin: '<path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/>',
    map: '<polygon points="1 6 1 22 8 18 16 22 23 18 23 2 16 6 8 2 1 6"/><line x1="8" y1="2" x2="8" y2="18"/><line x1="16" y1="6" x2="16" y2="22"/>',
    clock: '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>',
    edit: '<path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.12 2.12 0 0 1 3 3L12 15l-4 1 1-4z"/>',
    ext: '<path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/><polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/>',
    copy: '<rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
    verify: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><polyline points="9 12 11 14 15 10"/>',
    merge: '<circle cx="18" cy="18" r="3"/><circle cx="6" cy="6" r="3"/><path d="M6 21V9a9 9 0 0 0 9 9"/>',
    next: '<polyline points="9 18 15 12 9 6"/>'
  };
  function ico(n, cls) { return '<svg class="' + (cls || 'i') + '" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + (ICO[n] || '') + '</svg>'; }

  /* ---------- compresión de imágenes ---------- */
  function comprimir(file, max, q) {
    max = max || 1280; q = q || 0.62;
    return new Promise(function (res, rej) {
      var fr = new FileReader();
      fr.onload = function () {
        var img = new Image();
        img.onload = function () {
          var k = Math.min(1, max / Math.max(img.width, img.height)), c = document.createElement('canvas');
          c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
          c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
          res(c.toDataURL('image/jpeg', q));
        };
        img.onerror = rej; img.src = fr.result;
      };
      fr.onerror = rej; fr.readAsDataURL(file);
    });
  }

  W.CES = { CFG: CFG, rpc: rpc, hoyISO: hoyISO, addDays: addDays, diffDays: diffDays, fmtFecha: fmtFecha, fmtCorta: fmtCorta, ciclo: ciclo, cicloInicio: cicloInicio, ciclosEntre: ciclosEntre,
    usd: usd, nf: nf, esc: esc, uuidOk: uuidOk, tipoBitacora: tipoBitacora, parseDTE: parseDTE, analisis: analisis, saldoAntes: saldoAntes, ico: ico, ICO: ICO, comprimir: comprimir, MESES: MESES };
})(window);
