/* Complemento "Cierre fiscal" — panel de tareas para Excel (Mac, Windows y web) */
(function () {
'use strict';
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => Number(n || 0).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const norm = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const MCOL = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N'];
const ls = { get(k, d) { try { const v = localStorage.getItem(k); return v ?? d } catch (e) { return d } }, set(k, v) { try { localStorage.setItem(k, v) } catch (e) { } } };
function num(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  let s = String(v).trim(); const neg = /^\(.*\)$/.test(s) || /^-/.test(s) || /-$/.test(s);
  const n = parseFloat(s.replace(/,/g, '').replace(/[^\d.]/g, '')) || 0; return neg ? -n : n;
}
function aFecha(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5 + 12 * 36e5);
  const s = String(v ?? '').trim(); let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/); if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}
const serial = d => Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 864e5);
const setMsg = (id, t, c) => { $(id).innerHTML = t ? `<div class="msg ${c || ''}">${t}</div>` : '' };

/* ---------------- Plantilla: posiciones ---------------- */
const T = {
  cat: { r0: 6, r1: 3005 }, bal: { r0: 6, r1: 10005 },
  nomina: { TOT: 7, GRA: 8, EXE: 9, ISR: 10, SUB: 11, ASI: 12, ISRA: 13 },
  decl: { ING: 7, ISR: 8, SAL: 9, ASI: 10, HON: 11, ARR: 12, IVA: 13, IVAF: 14, IVAR: 15, FP: 16 },
  hojas: ['Inicio', 'Parametros', 'Catalogo', 'Balanzas', 'EF', 'Declaraciones', 'Nomina', 'Retenciones', 'Perdidas', 'ISR_Provisional', 'IVA', 'Activo_Fijo', 'Conciliacion', 'ISR_Anual', 'CUFIN', 'CUCA', 'Flujo_Capital', 'Cruces', 'Anual_SAT']
};
const GRUPOS = [
  { n: 'Identificación', c: '#1F2A44', h: [['Inicio', 'Datos del contribuyente, índice y estado', 'Captura razón social y RFC. El recuadro de estado muestra cuántos cruces faltan.'], ['Parametros', 'Tasas, INPC, mapeo del código agrupador y tasas de deducción', 'Verifica la tasa de recargos de la LIF, el INPC y las tasas de los arts. 33 a 36 LISR. Aquí se indica si las balanzas vienen con signo "Deudor positivo".']] },
  { n: 'Contabilidad', c: '#1F4FB4', h: [['Catalogo', 'Catálogo y clasificación de cuentas', 'Las cuentas con código agrupador se clasifican solas. Corrige en las columnas L (rubro) y O (concepto fiscal); con balanzas de Excel sin código agrupador asigna el rubro de cada cuenta de detalle.'], ['Balanzas', '12 balanzas con verificación', 'Las columnas P y R en rojo indican saldos que no cuadran o que no siguen la secuencia mensual.'], ['EF', 'Balance y estado de resultados mensuales', 'La fila "Diferencia" debe quedar en cero cada mes.'], ['Flujo_Capital', 'Flujo de efectivo y cambios en el capital', 'Método indirecto con saldos de enero y diciembre.']] },
  { n: 'Pagos provisionales', c: '#C9A227', h: [['ISR_Provisional', 'Pagos provisionales de ISR', 'Art. 14 LISR. Captura coeficiente de utilidad y PTU pagada; incluye estímulo de la región fronteriza norte.'], ['IVA', 'IVA mensual en flujo de efectivo', 'Trasladado cobrado menos acreditable pagado, con arrastre de saldos a favor.'], ['Retenciones', 'Retenciones de ISR e IVA', 'Abonos del mes a las cuentas de retenciones clasificadas en el catálogo.'], ['Declaraciones', 'Lo declarado, actualización y recargos', 'Se llena con los acuses PDF; calcula accesorios si el pago fue posterior al día 17.'], ['Nomina', 'Visor de nómina del SAT', 'Totales mensuales del visor de CFDI de nómina para el patrón.']] },
  { n: 'Activo fijo', c: '#18794e', h: [['Activo_Fijo', 'Deducción de inversiones y depreciación', 'Arts. 31 a 36 LISR. Una fila por activo; meses completos de uso y actualización a la mitad del periodo.']] },
  { n: 'Cierre anual', c: '#8a3ffc', h: [['Conciliacion', 'Conciliación contable-fiscal', 'Partidas automáticas y celdas amarillas para tus papeles de trabajo.'], ['Perdidas', 'Pérdidas fiscales por amortizar', 'Art. 57 LISR: 10 ejercicios, actualizadas a junio.'], ['ISR_Anual', 'Resultado fiscal, ISR, PTU y coeficiente', 'Arts. 9 y 14 LISR.'], ['CUFIN', 'Cuenta de utilidad fiscal neta', 'Art. 77 LISR: histórico 2014 en adelante y CUFIN hasta 2013.'], ['CUCA', 'Cuenta de capital de aportación', 'Art. 78 LISR.'], ['Anual_SAT', 'Resumen para la declaración anual', 'Apoyo para capturar en el portal del SAT.']] },
  { n: 'Herramientas', c: '#b4232a', h: [['Cruces', 'Cédula de cruces y controles', '32 controles con semáforo; "Revisar" indica diferencias mayores a la tolerancia.']] }
];

/* ---------------- Navegación ---------------- */
const VISTAS = ['inicio', 'importar', 'inpc', 'panel', 'revision', 'anterior'];
function ruta() {
  const v = VISTAS.includes(location.hash.slice(1)) ? location.hash.slice(1) : 'inicio';
  VISTAS.forEach(x => $('v-' + x).hidden = x !== v);
  document.querySelectorAll('#nav a').forEach(a => { if (a.getAttribute('href') === '#' + v) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current') });
  if (v === 'panel') pintarPanel();
}
window.addEventListener('hashchange', ruta);

/* ---------------- Excel helpers ---------------- */
async function hayPlantilla() {
  return Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject('Balanzas'); const c = ctx.workbook.worksheets.getItemOrNullObject('Cruces');
    await ctx.sync(); return !ws.isNullObject && !c.isNullObject;
  });
}
function col2(n) { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26) } return s }
async function escribirBloque(ctx, ws, r0, c0, filas, fmtText) {
  const CH = 2000;
  for (let i = 0; i < filas.length; i += CH) {
    const part = filas.slice(i, i + CH); const w = part[0].length;
    const addr = `${col2(c0)}${r0 + i}:${col2(c0 + w - 1)}${r0 + i + part.length - 1}`;
    const rg = ws.getRange(addr);
    if (fmtText) rg.numberFormat = part.map(r => r.map((_, j) => fmtText.includes(j) ? '@' : 'General'));
    rg.values = part;
    await ctx.sync();
  }
}

/* ---------------- Inicio ---------------- */
async function revisarEstado() {
  try {
    const ok = await hayPlantilla();
    $('estado').className = 'msg ' + (ok ? 'ok' : 'w');
    $('estado').innerHTML = ok ? 'Este libro es una plantilla de cierre fiscal. Ya puedes importar.' : 'El libro abierto no es la plantilla de cierre. Usa "Nueva plantilla" o abre la de tu cliente.';
    return ok;
  } catch (e) { $('estado').textContent = 'No se pudo leer el libro: ' + e.message; return false }
}
$('bNueva').addEventListener('click', async () => {
  try {
    if (!Office.context.requirements.isSetSupported('ExcelApi', '1.8')) throw new Error('Tu versión de Excel no permite crear libros desde el complemento.');
    setMsg('opMsg', 'Abriendo plantilla…');
    const buf = await (await fetch('Plantilla%20cierre%20fiscal%202026.xlsx')).arrayBuffer();
    let bin = ''; const u = new Uint8Array(buf); for (let i = 0; i < u.length; i += 0x8000) bin += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    await Excel.createWorkbook(btoa(bin));
    setMsg('opMsg', 'Se abrió una plantilla nueva en otra ventana. Guárdala con el nombre del cliente y abre ahí este panel.', 'ok');
  } catch (e) { setMsg('opMsg', esc(e.message) + ' Usa "Descargar plantilla" y ábrela en Excel.', 'w') }
});
$('bImprimir').addEventListener('click', async () => {
  try { await Excel.run(async ctx => { ctx.workbook.worksheets.getItem('Anual_SAT').activate(); await ctx.sync() }); setMsg('opMsg', 'Hoja Anual_SAT activa. Para imprimir usa Archivo › Imprimir.', 'ok') }
  catch (e) { setMsg('opMsg', 'No se encontró la hoja Anual_SAT.', 'w') }
});
$('bRespaldo').addEventListener('click', () => {
  setMsg('opMsg', 'Preparando respaldo…');
  Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { setMsg('opMsg', 'Excel no permitió generar el respaldo. Usa Archivo › Guardar una copia.', 'w'); return }
    const f = res.value, partes = []; let i = 0;
    const sig = () => f.getSliceAsync(i, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { f.closeAsync(); setMsg('opMsg', 'No se pudo leer el libro. Usa Archivo › Guardar una copia.', 'w'); return }
      partes.push(new Uint8Array(r.value.data)); i++;
      if (i < f.sliceCount) sig(); else {
        f.closeAsync();
        const d = new Date(), nombre = `Respaldo cierre ${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}.xlsx`;
        const url = URL.createObjectURL(new Blob(partes, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
        $('opMsg').innerHTML = `<div class="msg ok">Respaldo listo: <a href="${url}" download="${nombre}">${nombre}</a>. Si no se descarga, usa Archivo › Guardar una copia.</div>`;
        try { $('opMsg').querySelector('a').click() } catch (e) { }
      }
    }); sig();
  });
});

/* ---------------- Lectores ---------------- */
let lote = []; // {name, kind, ...}
const parseXML = t => { const d = new DOMParser().parseFromString(t, 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('XML mal formado'); return d.documentElement };
const ctas = r => [...r.getElementsByTagNameNS('*', 'Ctas')];
function mesDeTexto(t) {
  const n = norm(t); let m = n.match(/(?:al|hasta)\s+\d{1,2}[\/\- ](\d{1,2}|[a-z]{3,})[\/\- ]\d{2,4}/);
  const toM = x => /\d/.test(x) ? +x : (MESES.findIndex(k => k.startsWith(x.slice(0, 3))) + 1);
  if (m && toM(m[1]) >= 1) return toM(m[1]);
  m = n.match(new RegExp('\\b(' + MESES.join('|') + ')\\b')); if (m) return MESES.indexOf(m[1]) + 1;
  return 0;
}
function mesDeNombre(name) {
  const n = norm(name); const m = n.match(new RegExp('(' + MESES.map(x => x.slice(0, 3)).join('|') + ')'));
  if (m) return MESES.findIndex(k => k.startsWith(m[1])) + 1;
  const d = n.match(/(?:^|[^\d])(0?[1-9]|1[0-2])(?:[^\d]|$)/); return d ? +d[1] : 0;
}
async function leerArchivo(f) {
  const name = f.name, low = name.toLowerCase();
  if (low.endsWith('.zip')) {
    const z = await JSZip.loadAsync(await f.arrayBuffer()); const out = [];
    for (const e of Object.values(z.files)) {
      if (e.dir || /(^|\/)__macosx\//i.test(e.name)) continue;
      const b = await e.async('arraybuffer'); const nm = e.name.split('/').pop();
      out.push(...await leerArchivo({ name: nm, arrayBuffer: async () => b, text: async () => new TextDecoder().decode(b) }));
    }
    return out;
  }
  try {
    if (low.endsWith('.xml')) return [leerXML(name, await f.text())];
    if (low.endsWith('.pdf')) return [await leerPDF(name, await f.arrayBuffer())];
    if (/\.(xlsx|xlsm|xls|csv)$/.test(low)) return [leerTabla(name, await f.arrayBuffer())];
  } catch (e) { return [{ name, kind: 'error', info: e.message }] }
  return [{ name, kind: 'otro', info: 'Tipo de archivo no reconocido' }];
}
function leerXML(name, t) {
  const r = parseXML(t), tipo = r.localName;
  if (tipo === 'Catalogo') {
    const rows = ctas(r).map(c => [c.getAttribute('NumCta') || '', c.getAttribute('Desc') || '', c.getAttribute('Natur') || '', c.getAttribute('CodAgrup') || '', c.getAttribute('SubCtaDe') || '', c.getAttribute('Nivel') || '']);
    return { name, kind: 'catalogo', rows, rfc: r.getAttribute('RFC') || '', anio: +r.getAttribute('Anio') || 0, info: `${rows.length} cuentas` };
  }
  if (tipo === 'Balanza') {
    const mes = +r.getAttribute('Mes'); const tipoEnv = r.getAttribute('TipoEnvio') || 'N';
    const rows = ctas(r).map(c => [c.getAttribute('NumCta') || '', num(c.getAttribute('SaldoIni')), num(c.getAttribute('Debe')), num(c.getAttribute('Haber')), num(c.getAttribute('SaldoFin'))]);
    return { name, kind: mes === 13 ? 'otro' : 'balanza', mes, envio: tipoEnv, signo: 'Naturaleza', rows, rfc: r.getAttribute('RFC') || '', anio: +r.getAttribute('Anio') || 0, info: mes === 13 ? 'Balanza de ajustes (mes 13): no se usa' : `${rows.length} cuentas${tipoEnv === 'C' ? ' · complementaria' : ''}` };
  }
  if (tipo === 'Comprobante') return { name, kind: 'otro', info: 'CFDI: para facturas usa el Lector de CFDI' };
  return { name, kind: 'otro', info: 'XML no reconocido' };
}
function filasDe(buf, name) {
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  return { wb, rows: XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' }) };
}
function buscarEnc(rows, reqs, max = 40) {
  for (let i = 0; i < Math.min(max, rows.length); i++) { const t = rows[i].map(norm); if (reqs.every(q => t.some(c => q.test(c)))) return i } return -1;
}
const colI = (t, ...pats) => { for (const p of pats) { const j = t.findIndex(c => p.test(c)); if (j >= 0) return j } return -1 };
function leerTabla(name, buf) {
  const { wb, rows } = filasDe(buf, name);
  if (wb.SheetNames.includes('Cruces') && wb.SheetNames.includes('Balanzas')) return { name, kind: 'otro', info: 'Es un libro de cierre: para traerlo usa "Año anterior"' };
  // Visor de nómina
  let h = buscarEnc(rows, [/percep/]);
  if (h >= 0) { const t = rows[h].map(norm); if (colI(t, /exent/) >= 0 || colI(t, /isr|retenid/) >= 0) return leerNomina(name, rows, h, t) }
  // Balanza con columna Mes
  h = buscarEnc(rows, [/^mes$|^periodo$/, /cuenta/, /saldo|inicial/]);
  if (h >= 0) {
    const t = rows[h].map(norm); const cm = colI(t, /^mes$|^periodo$/), cc = colI(t, /^cuenta|num.*cta|^codigo/), cd = colI(t, /desc|nombre/);
    const csi = colI(t, /inicial/), cdb = colI(t, /cargo|debe/), cab = colI(t, /abono|haber/), csf = colI(t, /final|actual/);
    if ([cm, cc, csi, cdb, cab, csf].some(x => x < 0)) return { name, kind: 'error', info: 'Faltan columnas (mes, cuenta, saldo inicial, cargos, abonos, saldo final)' };
    const porMes = {};
    for (const r of rows.slice(h + 1)) { const m = Math.round(num(r[cm])); if (!(m >= 1 && m <= 12) || String(r[cc]).trim() === '') continue; (porMes[m] = porMes[m] || []).push([String(r[cc]).trim(), num(r[csi]), num(r[cdb]), num(r[cab]), num(r[csf]), cd >= 0 ? String(r[cd]).trim() : '']) }
    return { name, kind: 'balanzas', porMes, signo: 'Naturaleza', info: `Meses ${Object.keys(porMes).join(', ')}` };
  }
  // Balanza de un mes (CONTPAQi, COI, Control 2000…)
  h = buscarEnc(rows, [/cuenta|codigo/, /cargo|debe|debito/, /abono|haber|credito/]);
  if (h >= 0) return leerBalanzaSistema(name, rows, h);
  // Catálogo
  h = buscarEnc(rows, [/cuenta/, /natur|agrupador/]);
  if (h >= 0) {
    const t = rows[h].map(norm); const cc = colI(t, /^cuenta$|^num|^codigo|cuenta(?!.*padre)/), cd = colI(t, /desc|nombre/), cn = colI(t, /natur/), ca = colI(t, /agrupador/), cp = colI(t, /padre|subcta|mayor/), cv = colI(t, /nivel/);
    const g = (r, j) => j < 0 || r[j] === undefined || r[j] === null ? '' : String(r[j]).trim();
    const out = rows.slice(h + 1).filter(r => g(r, cc)).map(r => [g(r, cc), g(r, cd), g(r, cn).slice(0, 1).toUpperCase(), g(r, ca), g(r, cp), g(r, cv)]);
    return { name, kind: 'catalogo', rows: out, info: `${out.length} cuentas` };
  }
  return { name, kind: 'otro', info: 'No se reconoció el contenido' };
}
function leerBalanzaSistema(name, rows, h) {
  // Encabezado de una o dos filas (p. ej. "Saldo inicial" arriba y "Deudor | Acreedor" abajo)
  const topRaw = h > 0 ? rows[h - 1].map(norm) : [];
  const usarTop = topRaw.filter(Boolean).length >= 2; let last = '';
  const t = rows[h].map((c, j) => { if (topRaw[j]) last = topRaw[j]; return norm((usarTop ? last + ' ' : '') + norm(c)) });
  const find = (...ps) => t.findIndex(c => ps.every(p => p.test(c)));
  const cc = t.findIndex(c => /cuenta|codigo/.test(c) && !/nombre|desc/.test(c));
  const cdesc = t.findIndex(c => /nombre|desc/.test(c));
  const cdb = find(/cargo|debe|debito/), cab = find(/abono|haber|credito/);
  let siD = find(/inicial|anterior/, /deud/), siA = find(/inicial|anterior/, /acree/), sfD = find(/final|actual/, /deud/), sfA = find(/final|actual/, /acree/);
  let si = find(/inicial|anterior/), sf = find(/final|actual/);
  const par = siD >= 0 && siA >= 0 && sfD >= 0 && sfA >= 0;
  if (cc < 0 || cdb < 0 || cab < 0 || (!par && (si < 0 || sf < 0))) return { name, kind: 'error', info: 'Parece balanza pero no encontré las columnas de saldo inicial y final' };
  const out = [];
  for (const r of rows.slice(h + 1)) {
    const cta = String(r[cc] ?? '').trim(); if (!cta || !/\d/.test(cta)) continue;
    const vSI = par ? num(r[siD]) - num(r[siA]) : num(r[si]); const vSF = par ? num(r[sfD]) - num(r[sfA]) : num(r[sf]);
    out.push([cta, vSI, num(r[cdb]), num(r[cab]), vSF, cdesc >= 0 ? String(r[cdesc] ?? '').trim() : '']);
  }
  const textoArriba = rows.slice(0, h).map(r => r.join(' ')).join(' ');
  const mes = mesDeTexto(textoArriba) || mesDeNombre(name);
  return { name, kind: 'balanza', mes, signo: par ? 'Deudor positivo' : 'Naturaleza', rows: out.map(r => r.slice(0, 5)), desc: Object.fromEntries(out.map(r => [r[0], r[5]])), info: `${out.length} cuentas${par ? ' · saldos deudor/acreedor' : ''}`, mesManual: true };
}
function leerNomina(name, rows, h, t) {
  const cf = colI(t, /fecha.*pago/, /fecha.*emisi/, /^fecha/), ctot = colI(t, /total.*percep/, /percepciones? total/, /^percepciones?$/), cgra = colI(t, /gravad/), cexe = colI(t, /exent/);
  const cisr = colI(t, /isr/, /retenid/, /impuesto/), csub = colI(t, /subsidio/), creg = colI(t, /regimen/), cest = colI(t, /estatus|estado|status/);
  if (cf < 0) return { name, kind: 'error', info: 'Visor de nómina sin columna de fecha' };
  const asim = ['05', '06', '07', '08', '09', '10', '11']; const meses = {}; let n = 0, canc = 0;
  for (const r of rows.slice(h + 1)) {
    const f = aFecha(r[cf]); if (!f) continue;
    if (cest >= 0 && /cancel/.test(norm(r[cest]))) { canc++; continue }
    const g = j => j >= 0 ? num(r[j]) : 0; const reg = (String(r[creg] ?? '').replace(/\D/g, '').slice(0, 2) || '02').padStart(2, '0');
    const k = f.getFullYear() + '-' + (f.getMonth() + 1); const b = meses[k] = meses[k] || { TOT: 0, GRA: 0, EXE: 0, ISR: 0, SUB: 0, ASI: 0, ISRA: 0 };
    if (creg >= 0 && asim.includes(reg)) { b.ASI += g(ctot) || g(cgra) + g(cexe); b.ISRA += g(cisr) } else { b.TOT += g(ctot) || g(cgra) + g(cexe); b.GRA += g(cgra); b.EXE += g(cexe); b.ISR += g(cisr); b.SUB += g(csub) }
    n++;
  }
  return { name, kind: 'nomina', meses, info: `${n} comprobantes${canc ? `, ${canc} cancelados omitidos` : ''}` };
}
let pdfjsListo = null;
const script = src => new Promise((ok, ko) => { const e = document.createElement('script'); e.src = src; e.onload = ok; e.onerror = () => ko(new Error('No se pudo cargar ' + src)); document.head.appendChild(e) });
async function pdfjs() { if (!pdfjsListo) pdfjsListo = (async () => { await script('lib/pdf.min.js'); await script('lib/pdf.worker.min.js'); window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js'; return window.pdfjsLib })(); return pdfjsListo }
const CONC = [['IVAR', [/iva.{0,15}retenc/, /retenc.{0,20}iva/]], ['SAL', [/retenc.{0,40}salario/, /salarios.{0,30}retenc/]], ['ASI', [/asimilad/]], ['HON', [/servicios profesionales/, /honorarios/]], ['ARR', [/arrendamiento/]], ['ISR', [/isr personas morales/, /impuesto sobre la renta.{0,30}personas morales/, /isr.{0,20}pago provisional/]], ['IVA', [/impuesto al valor agregado/, /\biva\b/]]];
const RXM = /\$?\s*(-?[\d,]+(?:\.\d{1,2})?)/g;
async function leerPDF(name, buf) {
  const L = await pdfjs(); const doc = await L.getDocument({ data: new Uint8Array(buf), isEvalSupported: false }).promise; const lineas = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const tc = await (await doc.getPage(p)).getTextContent(); const its = tc.items.filter(i => i.str && i.str.trim()).map(i => ({ s: i.str.trim(), x: i.transform[4], y: i.transform[5] })).sort((a, b) => b.y - a.y || a.x - b.x);
    let cur = null; for (const it of its) { if (!cur || Math.abs(cur.y - it.y) > 3) { cur = { y: it.y, t: [] }; lineas.push(cur) } cur.t.push(it.s) }
  }
  const L2 = lineas.map(l => norm(l.t.join(' '))); const todo = L2.join('\n');
  if (todo.length < 40) return { name, kind: 'error', info: 'PDF sin texto (¿escaneado?)' };
  let m = todo.match(new RegExp('periodo\\s*:?\\s*(' + MESES.join('|') + ')')); if (!m) return { name, kind: 'error', info: 'No se encontró el periodo del acuse' };
  const mes = MESES.indexOf(m[1]) + 1; const ej = (todo.match(/ejercicio\s*:?\s*(20\d\d)/) || [])[1];
  const fpm = todo.match(/fecha(?: y hora)? de (?:presentacion|pago)\s*:?\s*(\d{1,2}[\/-]\d{1,2}[\/-]\d{4})/); const fp = fpm ? aFecha(fpm[1]) : null;
  const val = {}; let act = null;
  for (const ln of L2) {
    for (const [k, ps] of CONC) if (/concepto|impuesto|retenc|iva|isr/.test(ln) && ps.some(p => p.test(ln))) { act = k; break }
    if (!act) continue; const nums = [...ln.matchAll(RXM)].map(x => num(x[1])).filter(x => !isNaN(x));
    if (/saldo a favor/.test(ln) && act === 'IVA' && nums.length) val.IVAF = nums[nums.length - 1];
    else if (/(cantidad a cargo|a cargo|cantidad a pagar|impuesto a cargo)/.test(ln) && nums.length && val[act] === undefined) val[act] = nums[nums.length - 1];
    const ing = ln.match(/ingresos (?:nominales|del periodo|obtenidos)[^\d$]*\$?\s*([\d,]+(?:\.\d{1,2})?)/); if (ing && act === 'ISR' && val.ING === undefined) val.ING = num(ing[1]);
  }
  if (!Object.keys(val).length) return { name, kind: 'error', info: `Acuse de ${MESES[mes - 1]} sin importes reconocidos; envíalo para ajustar el lector` };
  return { name, kind: 'acuse', mes, ej: ej ? +ej : 0, fp, val, info: `${MESES[mes - 1]}: ` + Object.entries(val).map(([k, v]) => `${k} ${fmt(v)}`).join(', ') };
}

/* ---------------- Importar: interfaz ---------------- */
const ETQ = { catalogo: 'Catálogo', balanza: 'Balanza', balanzas: 'Balanzas', nomina: 'Visor de nómina', acuse: 'Acuse', error: 'No se pudo leer', otro: 'Se omite' };
async function agregar(files) {
  const pr = $('prog'), bar = pr.querySelector('i'); pr.hidden = false; let i = 0;
  for (const f of files) { setMsg('iMsg', `Leyendo ${esc(f.name)}…`); lote.push(...await leerArchivo(f)); i++; bar.style.width = (i / files.length * 100) + '%' }
  pr.hidden = true; setMsg('iMsg', ''); pintarLote();
}
function pintarLote() {
  $('lista').hidden = !lote.length;
  $('lista').innerHTML = lote.map((x, i) => {
    const ok = ['catalogo', 'balanza', 'balanzas', 'nomina', 'acuse'].includes(x.kind); const w = x.kind === 'error' || (x.kind === 'balanza' && !x.mes);
    const sel = x.kind === 'balanza' && x.mesManual ? `<select data-i="${i}" aria-label="Mes">${['<option value="0">Mes…</option>'].concat(MESES.map((m, k) => `<option value="${k + 1}"${x.mes === k + 1 ? ' selected' : ''}>${m.slice(0, 3)}</option>`)).join('')}</select>` : (x.mes ? `<small>${MESES[x.mes - 1].slice(0, 3)}</small>` : '');
    return `<div class="it"><span class="dot ${w ? 'w' : ok ? '' : 'n'}"></span><div><b>${ETQ[x.kind]}</b><small>${esc(x.name)} · ${esc(x.info)}</small></div>${sel}</div>`;
  }).join('');
  const bal = {}; lote.filter(x => x.kind === 'balanza' && x.mes).forEach(x => bal[x.mes] = 1); lote.filter(x => x.kind === 'balanzas').forEach(x => Object.keys(x.porMes).forEach(m => bal[m] = 1));
  const cat = lote.find(x => x.kind === 'catalogo'); const nom = lote.filter(x => x.kind === 'nomina'); const acu = lote.filter(x => x.kind === 'acuse');
  $('resumen').hidden = !lote.length;
  $('resumen').innerHTML = [['Catálogo', cat ? cat.rows.length + ' cuentas' : (Object.keys(bal).length ? 'desde balanzas' : '—')], ['Balanzas', Object.keys(bal).length + ' de 12'], ['Nómina', nom.length ? Object.keys(nom.reduce((a, x) => Object.assign(a, x.meses), {})).length + ' meses' : '—'], ['Acuses', acu.length ? new Set(acu.map(x => x.mes)).size + ' meses' : '—']].map(([t, v]) => `<div><span>${t}</span><b>${esc(v)}</b></div>`).join('');
  const av = []; const signos = new Set(lote.filter(x => x.kind === 'balanza' || x.kind === 'balanzas').map(x => x.signo));
  if (signos.size > 1) av.push('Mezclaste balanzas XML con balanzas de Excel con saldos deudor/acreedor; usa un solo tipo.');
  if (lote.some(x => x.kind === 'balanza' && !x.mes)) av.push('Indica el mes de las balanzas marcadas en rojo.');
  const meses = Object.keys(bal).map(Number); const modoAnio = (document.querySelector('input[name=modo]:checked') || {}).value === 'anio';
  if (modoAnio && meses.length && meses.length < 12) av.push('Modo año completo: se borrarán las balanzas del libro y solo quedarán ' + meses.length + ' mes(es). Faltan: ' + [...Array(12).keys()].map(k => k + 1).filter(m => !bal[m]).map(m => MESES[m - 1]).join(', ') + '. Si solo quieres agregar estos meses, elige "Mes por mes".');
  $('avisos').innerHTML = av.map(a => `<div class="msg w">${esc(a)}</div>`).join('');
  $('bCargar').disabled = !lote.some(x => ['catalogo', 'balanza', 'balanzas', 'nomina', 'acuse'].includes(x.kind)) || lote.some(x => x.kind === 'balanza' && !x.mes);
}
$('lista').addEventListener('change', e => { const s = e.target.closest('select[data-i]'); if (!s) return; lote[+s.dataset.i].mes = +s.value; pintarLote() });
$('fIn').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; if (f.length) agregar(f) });
const dz = $('drop');
['dragenter', 'dragover'].forEach(t => dz.addEventListener(t, e => { e.preventDefault(); dz.classList.add('on') }));
['dragleave', 'drop'].forEach(t => dz.addEventListener(t, e => { e.preventDefault(); dz.classList.remove('on') }));
dz.addEventListener('drop', e => { const f = [...(e.dataTransfer?.files || [])]; if (f.length) agregar(f) });
document.querySelectorAll('input[name=modo]').forEach(r => r.addEventListener('change', () => pintarLote()));
$('bLimpiar').addEventListener('click', () => { lote = []; pintarLote(); setMsg('iMsg', '') });

function consolidar() {
  // Balanzas: por mes, la complementaria gana a la normal
  const bal = {}; let signo = 'Naturaleza'; const descBal = {};
  for (const x of lote) {
    if (x.kind === 'balanza' && x.mes >= 1 && x.mes <= 12) { if (!bal[x.mes] || x.envio === 'C' || bal[x.mes].envio !== 'C') bal[x.mes] = x; signo = x.signo; Object.assign(descBal, x.desc || {}) }
    if (x.kind === 'balanzas') for (const [m, rows] of Object.entries(x.porMes)) { bal[m] = { rows: rows.map(r => r.slice(0, 5)), envio: 'E' }; rows.forEach(r => { if (r[5]) descBal[r[0]] = r[5] }); signo = x.signo }
  }
  let cat = lote.find(x => x.kind === 'catalogo');
  let catRows = cat ? cat.rows : null;
  const derivado = (() => {
    const vistos = new Map(); for (const m of Object.keys(bal).sort((a, b) => a - b)) for (const r of bal[m].rows) if (!vistos.has(r[0])) vistos.set(r[0], descBal[r[0]] || '');
    return [...vistos].map(([c, d]) => [c, d, '', '', '', '']);
  })();
  const desc = Object.fromEntries((catRows || []).map(r => [r[0], r[1]]));
  // Con catálogo tomado de balanzas de sistema: detectar cuentas de mayor (su código sin ceros finales es prefijo de otra cuenta)
  const mayores = new Set();
  if (!cat && derivado.length) {
    const dig = derivado.map(r => String(r[0]).replace(/\D/g, ''));
    dig.forEach((d, i) => { const base = d.replace(/0+$/, ''); if (base && dig.some((o, j) => j !== i && o !== d && o.startsWith(base))) mayores.add(derivado[i][0]) });
  }
  const filasBal = []; for (const m of Object.keys(bal).map(Number).sort((a, b) => a - b)) for (const r of bal[m].rows) filasBal.push([m, String(r[0]), desc[r[0]] || descBal[r[0]] || '', r[1], r[2], r[3], r[4]]);
  const nom = {}; lote.filter(x => x.kind === 'nomina').forEach(x => Object.assign(nom, x.meses));
  const decl = {}; lote.filter(x => x.kind === 'acuse').sort((a, b) => (a.fp || 0) - (b.fp || 0)).forEach(x => { decl[x.mes] = Object.assign(decl[x.mes] || {}, x.val); if (x.fp) decl[x.mes].FP = x.fp });
  const rfc = (lote.find(x => x.rfc) || {}).rfc || ''; const anio = (lote.find(x => x.anio) || {}).anio || 0;
  const mesesNuevos = new Set(Object.keys(bal).map(Number));
  return { catRows, derivado, catDeBalanza: !cat && !!catRows, mayores, filasBal, mesesNuevos, signo, nom, decl, rfc, anio };
}
$('bCargar').addEventListener('click', async () => {
  $('bCargar').disabled = true; setMsg('iMsg', 'Cargando al libro…');
  try {
    if (!await hayPlantilla()) throw new Error('El libro abierto no es la plantilla de cierre.');
    const d = consolidar(); const conservar = $('cConserva').checked; const res = [];
    await Excel.run(async ctx => {
      const wb = ctx.workbook;
      const C = wb.worksheets.getItem('Catalogo'); const prev = C.getRange(`B${T.cat.r0}:P${T.cat.r1}`); prev.load('values');
      const Bx = wb.worksheets.getItem('Balanzas').getRange(`B${T.bal.r0}:H${T.bal.r1}`); Bx.load('values');
      const P9 = wb.worksheets.getItem('Parametros').getRange('C9'); P9.load('values'); await ctx.sync();
      const modo = (document.querySelector('input[name=modo]:checked') || {}).value || 'mes';
      const catPrev = prev.values.filter(r => r[0] !== '' && r[0] !== null);
      if (!d.catRows && d.derivado.length) {
        if (!catPrev.length) { d.catRows = d.derivado; d.catDeBalanza = true }
        else {
          const ya = new Set(catPrev.map(r => String(r[0]))); const nuevas = d.derivado.filter(r => !ya.has(String(r[0])));
          if (nuevas.length) {
            const r0 = T.cat.r0 + catPrev.length; await escribirBloque(ctx, C, r0, 1, nuevas.map(r => r.map(v => String(v ?? ''))), [0, 3, 4]);
            const vals = nuevas.map(r => [d.mayores.has(r[0]) ? 0 : '']); if (d.mayores.size) { C.getRange(`I${r0}:I${r0 + nuevas.length - 1}`).values = vals; await ctx.sync() }
            res.push(`${nuevas.length} cuentas nuevas agregadas al catálogo (clasifícalas)`);
          }
        }
      }
      if (d.catRows && d.catRows.length) {
        const man = {}; if (conservar) prev.values.forEach(r => { if (r[0] !== '' && (r[7] !== '' || r[10] !== '' || r[13] !== '')) man[String(r[0])] = [r[7], r[10], r[13]] });
        C.getRange(`B${T.cat.r0}:G${T.cat.r1}`).clear('Contents'); C.getRange(`I${T.cat.r0}:I${T.cat.r1}`).clear('Contents'); C.getRange(`L${T.cat.r0}:L${T.cat.r1}`).clear('Contents'); C.getRange(`O${T.cat.r0}:O${T.cat.r1}`).clear('Contents'); await ctx.sync();
        const rows = d.catRows.slice(0, 3000).map(r => r.map(v => String(v ?? '')));
        await escribirBloque(ctx, C, T.cat.r0, 1, rows, [0, 3, 4]);
        if (Object.keys(man).length) {
          for (const [k, colL] of [[0, 'I'], [1, 'L'], [2, 'O']]) { const vals = rows.map(r => [man[r[0]] ? man[r[0]][k] : '']); const rg = C.getRange(`${colL}${T.cat.r0}:${colL}${T.cat.r0 + rows.length - 1}`); rg.values = vals }
          await ctx.sync(); res.push(`clasificación manual conservada en ${rows.filter(r => man[r[0]]).length} cuentas`);
        }
        if (d.mayores.size) { const vals = rows.map(r => [man[r[0]] && man[r[0]][0] !== '' ? man[r[0]][0] : (d.mayores.has(r[0]) ? 0 : '')]); C.getRange(`I${T.cat.r0}:I${T.cat.r0 + rows.length - 1}`).values = vals; await ctx.sync() }
        res.push(`catálogo: ${rows.length} cuentas${d.catDeBalanza ? ` (tomado de las balanzas; ${d.mayores.size} marcadas como cuentas de mayor; clasifica el rubro de cada cuenta de detalle)` : ''}`);
      }
      if (d.filasBal.length) {
        const previas = modo === 'anio' ? [] : Bx.values.filter(r => r[1] !== '' && r[1] !== null && !d.mesesNuevos.has(Number(r[0]))).map(r => [Number(r[0]), String(r[1]), r[2], r[3], r[4], r[5], r[6]]);
        const signoLibro = String(P9.values[0][0] || 'Naturaleza');
        if (previas.length && signoLibro !== d.signo) {
          // Igualar la convención de signos de los meses nuevos a la del libro, usando la naturaleza del catálogo
          const nat = {}; catPrev.forEach(r => { nat[String(r[0])] = String(r[2] || '').toUpperCase() });
          let sinNat = 0;
          d.filasBal.forEach(r => { const n = nat[r[1]]; if (!n) { sinNat++; return } if (n.startsWith('A')) { r[3] = -Number(r[3] || 0); r[6] = -Number(r[6] || 0) } });
          res.push(`los meses nuevos se ajustaron a la convención de signos del libro (${signoLibro})` + (sinNat ? `; ${sinNat} renglones sin naturaleza en el catálogo: revísalos` : ''));
          d.signo = signoLibro;
        }
        if (modo === 'anio') res.push('modo año completo: se reemplazaron todas las balanzas');
        const todas = previas.concat(d.filasBal).sort((a, b) => a[0] - b[0]);
        if (previas.length) res.push(`se conservaron los meses ya cargados: ${[...new Set(previas.map(r => r[0]))].join(', ')}`);
        const B = wb.worksheets.getItem('Balanzas'); B.getRange(`B${T.bal.r0}:H${T.bal.r1}`).clear('Contents'); await ctx.sync();
        await escribirBloque(ctx, B, T.bal.r0, 1, todas.slice(0, 10000), [1]);
        d.filasBal = todas;
        wb.worksheets.getItem('Parametros').getRange('C9').values = [[d.signo]];
        res.push(`balanzas: ${new Set(d.filasBal.map(r => r[0])).size} meses, ${d.filasBal.length} renglones (signos: ${d.signo})`);
      }
      const nk = Object.keys(d.nom);
      if (nk.length) {
        const N = wb.worksheets.getItem('Nomina'); const anioN = d.anio || null; let n = 0;
        for (const k of nk) { const [y, m] = k.split('-').map(Number); if (anioN && y !== anioN) continue; for (const [c, r] of Object.entries(T.nomina)) N.getRange(`${MCOL[m - 1]}${r}`).values = [[Math.round(d.nom[k][c] * 100) / 100]]; n++ }
        await ctx.sync(); res.push(`nómina: ${n} meses`);
      }
      const dk = Object.keys(d.decl);
      if (dk.length) {
        const D = wb.worksheets.getItem('Declaraciones');
        for (const m of dk) for (const [c, v] of Object.entries(d.decl[m])) { const r = T.decl[c]; if (!r) continue; const rg = D.getRange(`${MCOL[m - 1]}${r}`); if (c === 'FP') { rg.values = [[serial(v)]]; rg.numberFormat = [['dd/mm/yyyy']] } else rg.values = [[v]] }
        await ctx.sync(); res.push(`declaraciones: ${dk.length} meses`);
      }
      const I = wb.worksheets.getItem('Inicio').getRange('C6'); I.load('values'); const P = wb.worksheets.getItem('Parametros').getRange('C5'); P.load('values'); await ctx.sync();
      if (d.rfc && !I.values[0][0]) I.values = [[d.rfc]];
      if (d.anio && d.anio !== P.values[0][0]) res.push(`ojo: los archivos son del ejercicio ${d.anio} y la plantilla es de ${P.values[0][0]}`);
      await ctx.sync();
    });
    setMsg('iMsg', 'Listo: ' + res.map(esc).join('; ') + '. Revisa la hoja Cruces.', 'ok');
  } catch (e) { setMsg('iMsg', 'No se pudo cargar: ' + esc(e.message), 'w') }
  $('bCargar').disabled = false;
});

/* ---------------- INPC ---------------- */
$('tok').value = ls.get('cf.tok', ''); $('ind').value = ls.get('cf.ind', '628194');
async function escribirINPC(serie) {
  return Excel.run(async ctx => {
    const P = ctx.workbook.worksheets.getItem('Parametros'); const rg = P.getRange('F5:I400'); rg.load('values'); await ctx.sync();
    const vals = rg.values; let fin = vals.findIndex(r => r[0] === '' || r[0] === null); if (fin < 0) fin = vals.length;
    let n = 0; const out = vals.slice(0, fin).map(r => { const k = `${r[0]}-${r[1]}`; if (serie[k]) { n++; return [serie[k]] } return [r[3]] });
    P.getRange(`I5:I${4 + fin}`).values = out; await ctx.sync(); return n;
  });
}
$('bInegi').addEventListener('click', async () => {
  const tok = $('tok').value.trim(), ind = $('ind').value.trim() || '628194'; ls.set('cf.tok', tok); ls.set('cf.ind', ind);
  if (!tok) { setMsg('inpcMsg', 'Captura tu token del INEGI.', 'w'); return }
  setMsg('inpcMsg', 'Consultando al INEGI…');
  try {
    const r = await fetch(`https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/${encodeURIComponent(ind)}/es/0700/false/BIE/2.0/${encodeURIComponent(tok)}?type=json`);
    const j = await r.json(); const serie = {};
    for (const o of j.Series[0].OBSERVATIONS) { const [y, m] = o.TIME_PERIOD.split('/'); if (o.OBS_VALUE !== '' && o.OBS_VALUE !== null) serie[`${+y}-${+m}`] = +o.OBS_VALUE }
    const n = await escribirINPC(serie); setMsg('inpcMsg', `INPC cargado: ${n} meses.`, 'ok');
  } catch (e) { setMsg('inpcMsg', 'El INEGI no respondió a la consulta desde Excel (' + esc(e.message) + '). Descarga la serie en su sitio y pégala abajo.', 'w') }
});
$('bPegar').addEventListener('click', async () => {
  const serie = {}; for (const ln of $('txInpc').value.split(/\r?\n/)) {
    let m = ln.match(/(\d{4})\s*[\/\-,;\t ]\s*(\d{1,2})\s*[,;\t ]+\s*([\d.,]+)/) || null;
    if (m) { serie[`${+m[1]}-${+m[2]}`] = num(m[3]); continue }
    m = norm(ln).match(/([a-z]{3})[a-z]*\.?\s*[\/\- ]?\s*(\d{4})\s*[,;\t ]+\s*([\d.,]+)/); if (m) { const k = MESES.findIndex(x => x.startsWith(m[1])); if (k >= 0) serie[`${+m[2]}-${k + 1}`] = num(m[3]) }
  }
  if (!Object.keys(serie).length) { setMsg('inpcMsg', 'No reconocí datos. Usa líneas como "2026/01  140.405".', 'w'); return }
  try { const n = await escribirINPC(serie); setMsg('inpcMsg', `INPC cargado: ${n} meses.`, 'ok') } catch (e) { setMsg('inpcMsg', 'No se pudo escribir: ' + esc(e.message), 'w') }
});

/* ---------------- Panel de hojas ---------------- */
let panelPintado = false;
function pintarPanel() {
  if (panelPintado) return; panelPintado = true;
  $('grupos').innerHTML = GRUPOS.map((g, gi) => `<div class="grp" style="--c:${g.c}"><h3>${esc(g.n)}<button data-g="${gi}">Solo este grupo</button></h3>${g.h.map(([s, d]) => `<button class="sh" data-s="${s}"><b>${esc(s)}</b><span>${esc(d)}</span></button>`).join('')}</div>`).join('');
}
$('grupos').addEventListener('click', async e => {
  const s = e.target.closest('[data-s]'), g = e.target.closest('[data-g]');
  try {
    if (s) {
      const info = GRUPOS.flatMap(x => x.h).find(h => h[0] === s.dataset.s);
      await Excel.run(async ctx => { const ws = ctx.workbook.worksheets.getItem(s.dataset.s); ws.visibility = 'Visible'; ws.activate(); await ctx.sync() });
      $('guia').innerHTML = `<div class="guide"><b>${esc(info[0])}</b><br>${esc(info[2])}</div>`;
    } else if (g) {
      const ver = GRUPOS[+g.dataset.g].h.map(h => h[0]);
      await Excel.run(async ctx => {
        const wss = ctx.workbook.worksheets; for (const n of ver) wss.getItem(n).visibility = 'Visible'; wss.getItem(ver[0]).activate(); await ctx.sync();
        for (const n of T.hojas) if (!ver.includes(n)) { const w = wss.getItemOrNullObject(n); await ctx.sync(); if (!w.isNullObject) w.visibility = 'Hidden' }
        await ctx.sync();
      });
    }
  } catch (err) { $('guia').innerHTML = `<div class="msg w">${esc(err.message)}</div>` }
});
$('bTodas').addEventListener('click', async () => {
  try { await Excel.run(async ctx => { for (const n of T.hojas) { const w = ctx.workbook.worksheets.getItemOrNullObject(n); await ctx.sync(); if (!w.isNullObject) w.visibility = 'Visible' } await ctx.sync() }) } catch (e) { }
});

/* ---------------- Revisión ---------------- */
$('bRevisar').addEventListener('click', async () => {
  try {
    const v = await Excel.run(async ctx => { const r = ctx.workbook.worksheets.getItem('Cruces').getRange('B5:H45'); r.load('values'); await ctx.sync(); return r.values });
    const filas = v.filter(r => r[1] !== '' && r[1] !== null); const mal = filas.filter(r => r[5] === 'Revisar');
    $('rev').innerHTML = `<div class="sum"><div><span>Correctos</span><b>${filas.length - mal.length}</b></div><div><span>Por revisar</span><b>${mal.length}</b></div></div>` +
      (mal.length ? `<div class="list">${mal.map(r => `<div class="it"><span class="dot w"></span><div><b>${esc(r[1])}</b><small>Diferencia: ${typeof r[4] === 'number' ? fmt(r[4]) : esc(r[4])} · ${esc(r[6])}</small></div><span></span></div>`).join('')}</div>` : '<div class="msg ok">Todos los cruces están correctos.</div>');
  } catch (e) { $('rev').innerHTML = `<div class="msg w">No se encontró la hoja Cruces.</div>` }
});
$('bIrCruces').addEventListener('click', () => Excel.run(async ctx => { ctx.workbook.worksheets.getItem('Cruces').activate(); await ctx.sync() }).catch(() => { }));

/* ---------------- Año anterior ---------------- */
function hojaAoA(wb, n) { const s = wb.Sheets[n]; if (!s || !s['!ref']) return []; const rg = XLSX.utils.decode_range(s['!ref']); rg.s.r = 0; rg.s.c = 0; return XLSX.utils.sheet_to_json(s, { header: 1, raw: true, defval: '', range: rg }) }
function filaEtq(aoa, etq) { const k = norm(etq); return aoa.findIndex(r => norm(r[1]) === k) }
function valEtq(aoa, etq, col = 2) { const i = filaEtq(aoa, etq); return i >= 0 ? aoa[i][col] : '' }
$('fAnt').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  setMsg('antMsg', 'Leyendo libro del año anterior…');
  try {
    if (!await hayPlantilla()) throw new Error('El libro abierto no es la plantilla de cierre.');
    const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
    if (!wb.SheetNames.includes('Cruces')) throw new Error('El archivo no es un libro de cierre fiscal.');
    const A = n => hojaAoA(wb, n);
    const ini = A('Inicio'), par = A('Parametros'), cat = A('Catalogo'), af = A('Activo_Fijo'), pe = A('Perdidas'), ia = A('ISR_Anual'), ip = A('ISR_Provisional'), iva = A('IVA'), cu = A('CUFIN'), cc = A('CUCA');
    const ejAnt = +par[4][2] || 0; const hecho = [];
    if (!ia.length || (ia[4] && ia[4][2] === '' && ia[17] && ia[17][2] === '')) throw new Error('El libro anterior no tiene valores calculados. Ábrelo y guárdalo en Excel antes de traerlo.');
    await Excel.run(async ctx => {
      const W = n => ctx.workbook.worksheets.getItem(n);
      const P = W('Parametros').getRange('C5'); P.load('values'); await ctx.sync(); const ejAct = P.values[0][0];
      if (ejAnt && ejAct && ejAct !== ejAnt + 1) hecho.push(`ojo: el libro anterior es de ${ejAnt} y este de ${ejAct}`);
      // Inicio y parámetros
      W('Inicio').getRange('C5:C7').values = [[ini[4]?.[2] ?? ''], [ini[5]?.[2] ?? ''], [ini[6]?.[2] ?? '']];
      W('Parametros').getRange('C9:C13').values = [[par[8]?.[2] || 'Naturaleza'], [par[9]?.[2] ?? 1], [par[10]?.[2] || 'No'], [par[11]?.[2] ?? 1], [par[12]?.[2] || 'No']];
      // INPC
      const serie = {}; for (const r of par.slice(4)) if (typeof r[5] === 'number' && typeof r[8] === 'number' && r[8] > 0) serie[`${r[5]}-${r[6]}`] = r[8];
      await ctx.sync();
      // Catálogo completo con clasificación
      const filasCat = cat.slice(5).filter(r => r[1] !== '' && r[1] !== null).slice(0, 3000);
      if (filasCat.length) {
        const C = W('Catalogo'); C.getRange(`B6:G3005`).clear('Contents'); await ctx.sync();
        await escribirBloque(ctx, C, 6, 1, filasCat.map(r => [1, 2, 3, 4, 5, 6].map(j => String(r[j] ?? ''))), [0, 3, 4]);
        for (const [j, L] of [[8, 'I'], [11, 'L'], [14, 'O']]) C.getRange(`${L}6:${L}${5 + filasCat.length}`).values = filasCat.map(r => [r[j] ?? '']);
        await ctx.sync(); hecho.push(`catálogo y clasificación (${filasCat.length} cuentas)`);
      }
      // Activos fijos vigentes
      const finAnt = ejAnt ? serial(new Date(ejAnt, 11, 31)) : Infinity;
      const act = af.slice(7).filter(r => r[5] !== '' && r[5] !== null && !(typeof r[6] === 'number' && r[6] <= finAnt));
      if (act.length) {
        const out = act.map(r => [r[1], r[2], r[3], r[4], r[5], '', '', num(r[8]) + num(r[17]), num(r[9]) + num(r[23]), r[10] ?? '']);
        const AF = W('Activo_Fijo'); AF.getRange('B8:K307').clear('Contents'); await ctx.sync();
        AF.getRange(`B8:K${7 + out.length}`).values = out; AF.getRange(`E8:E${7 + out.length}`).numberFormat = out.map(() => ['dd/mm/yyyy']);
        await ctx.sync(); hecho.push(`${out.length} activos fijos con deducción y depreciación acumuladas`);
      }
      // Pérdidas: remanentes vigentes + pérdida del ejercicio anterior
      const perd = {}; for (const r of pe.slice(6, 16)) if (typeof r[1] === 'number' && num(r[13]) > 0) perd[r[1]] = [num(r[2]), num(r[13]), ejAnt, 6];
      const pfe = num(valEtq(ia, 'Pérdida fiscal del ejercicio (si la hay)')); if (pfe > 0 && ejAnt) perd[ejAnt] = [pfe, pfe, '', ''];
      const PE = W('Perdidas'); const yrs = PE.getRange('B7:B16'); yrs.load('values'); await ctx.sync();
      const outP = yrs.values.map(([y]) => perd[y] || ['', '', '', '']); PE.getRange('C7:F16').values = outP; await ctx.sync();
      if (Object.keys(perd).length) hecho.push(`${Object.keys(perd).length} pérdidas por amortizar`);
      // Coeficiente de utilidad y PTU
      const uf = num(valEtq(ia, 'Utilidad (pérdida) fiscal')), ptu = num(valEtq(ia, 'Menos: PTU pagada en el ejercicio')), inn = num(valEtq(ia, 'Ingresos nominales del ejercicio')), ptuE = num(valEtq(ia, 'PTU del ejercicio'));
      W('ISR_Provisional').getRange('C5:C7').values = [[uf - ptu], [ptu], [inn]]; W('ISR_Provisional').getRange('C11').values = [[ptuE]];
      hecho.push(`coeficiente de utilidad (${valEtq(ia, 'Coeficiente de utilidad')}) y PTU por pagar ${fmt(ptuE)}`);
      // IVA saldo a favor
      const rSF = filaEtq(iva, 'Saldo a favor al cierre del mes'); const sfIva = rSF >= 0 ? num(iva[rSF][13]) : 0; W('IVA').getRange('C5').values = [[sfIva]];
      if (sfIva) hecho.push(`saldo a favor de IVA ${fmt(sfIva)}`);
      // CUFIN y CUCA
      const cuf = num(valEtq(cu, 'SALDO DE CUFIN AL CIERRE DEL EJERCICIO')), c13 = num(valEtq(cu, 'Saldo actualizado al cierre del ejercicio')), cuca = num(valEtq(cc, 'SALDO DE CUCA AL CIERRE DEL EJERCICIO'));
      W('CUFIN').getRange('C20').values = [[cuf]]; W('CUFIN').getRange('C44').values = [[c13]]; W('CUCA').getRange('C4').values = [[cuca]];
      hecho.push(`CUFIN ${fmt(cuf)}, CUCA ${fmt(cuca)}`);
      await ctx.sync();
      return serie;
    }).then(async serie => { const n = await escribirINPC(serie); if (n) hecho.push(`INPC (${n} meses)`) });
    setMsg('antMsg', 'Se trajo del año anterior: ' + hecho.map(esc).join('; ') + '. Ahora importa las balanzas del ejercicio actual.', 'ok');
  } catch (err) { setMsg('antMsg', 'No se pudo: ' + esc(err.message), 'w') }
});

/* ---------------- Arranque ---------------- */
function iniciar() { ruta(); revisarEstado() }
if (window.Office && Office.onReady) Office.onReady(info => { if (info.host === Office.HostType.Excel) iniciar(); else $('global').innerHTML = '<div class="msg w">Este complemento funciona dentro de Excel.</div>' });
else { $('global').innerHTML = '<div class="msg w">Abre este panel desde Excel (pestaña Inicio › Cierre fiscal).</div>'; ruta() }
})();
